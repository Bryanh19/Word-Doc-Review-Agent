"""
Document Review Agent
=====================
A Claude-powered agent that reviews and edits Word documents (.docx).

How it works:
1. Reads your .docx file and extracts the text
2. Sends the text to Claude with instructions to review it
3. Claude returns a list of edits (fixes) and comments (questions/flags)
4. You approve or reject each change (in terminal or in Word)
5. Saves a new copy with only your approved changes

Two review modes:
  DEFAULT MODE — All changes go into Word as tracked changes. Open the
  file and use Review > Next Change to step through them one by one,
  clicking Accept or Reject for each.

  INTERACTIVE MODE — Each change is shown in the terminal with a
  colored diff. You approve/reject before anything touches the document.
  Use: python review_agent.py my_doc.docx --interactive

Requirements:
    pip install anthropic python-docx colorama
"""

import sys
import os
import json
from pathlib import Path

# --- Check dependencies before importing them ---
try:
    import anthropic
except ImportError:
    print("ERROR: 'anthropic' package not installed.")
    print("Run: pip install anthropic")
    sys.exit(1)

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("ERROR: 'python-docx' package not installed.")
    print("Run: pip install python-docx")
    sys.exit(1)

# colorama is optional — used for colored diffs in interactive mode
try:
    from colorama import init as colorama_init, Fore, Style
    colorama_init()
    HAS_COLOR = True
except ImportError:
    HAS_COLOR = False

from doc_utils import (
    extract_text_with_positions,
    extract_tables_with_context,
    apply_edits_and_comments,
    normalize_review_results,
)


# ============================================================
# CONFIGURATION - Edit these to customize the agent's behavior
# ============================================================

# Which Claude model to use (see README for options)
MODEL = "claude-sonnet-4-6"

# Maximum tokens Claude can use in its response
# Increase this for longer documents (an ~11k-word report needs ~16k)
MAX_TOKENS = 16384

# Timeout in seconds for the API call (default: 5 minutes)
# Increase for very long documents
API_TIMEOUT = 300

# The system prompt tells Claude HOW to review documents
# (loaded from system_prompt.txt so you can customize it easily)
SYSTEM_PROMPT_FILE = "system_prompt.txt"


def load_system_prompt() -> str:
    """Load the system prompt from the text file."""
    prompt_path = Path(__file__).parent / SYSTEM_PROMPT_FILE
    if not prompt_path.exists():
        print(f"WARNING: {SYSTEM_PROMPT_FILE} not found, using default prompt.")
        return "You are a professional document editor. Review the document for errors."
    return prompt_path.read_text(encoding="utf-8")


def build_review_request(document_text: str) -> str:
    """
    Build the message we send to Claude asking it to review the document.

    We ask Claude to return structured JSON so we can programmatically
    apply the edits to the Word document.
    """
    return f"""Please review the following document text. For each issue you find,
categorize it as either a "fix" (something you can correct directly) or a
"comment" (something that needs the author's input or judgment).

Return your response as a JSON object with this exact structure:
{{
    "summary": "Brief overall assessment of the document",
    "fixes": [
        {{
            "target_type": "paragraph",
            "paragraph_index": 0,
            "original_text": "the exact text to replace",
            "corrected_text": "the corrected version",
            "reason": "why this change was made"
        }},
        {{
            "target_type": "table_cell",
            "table_index": 0,
            "row_index": 1,
            "cell_index": 2,
            "original_text": "the exact text to replace in the cell",
            "corrected_text": "the corrected version",
            "reason": "why this change was made"
        }}
    ],
    "comments": [
        {{
            "target_type": "paragraph",
            "paragraph_index": 0,
            "highlighted_text": "the text this comment refers to",
            "comment": "your question or suggestion for the author"
        }},
        {{
            "target_type": "table_cell",
            "table_index": 0,
            "row_index": 1,
            "cell_index": 2,
            "highlighted_text": "the text this comment refers to",
            "comment": "your question or suggestion for the author"
        }}
    ]
}}

Rules:
- For spelling, grammar, punctuation, tense, capitalization, and whitespace errors:
  ALWAYS use "fixes" (correct them directly) — even inside table cells.
  Any mechanical correction shorter than a sentence MUST be a fix, not a comment.
- For tone, clarity, factual accuracy, or style concerns: use "comments" (flag for the author)
- For missing information or ambiguous statements: use "comments"
- For cross-reference mismatches, math errors, and data inconsistencies: use "comments"
- paragraph_index is 0-based (first paragraph = 0)
- original_text must be an EXACT match of text in the document
- CRITICAL: Each fix must be as SMALL as possible — fix ONE error at a time.
  Never bundle multiple corrections into one fix. If a sentence has 3 errors,
  create 3 separate fixes, each replacing only the specific wrong word(s).
  original_text should be just the error plus 1-3 words of context on each side.
- NEVER rewrite or rephrase sentences. Only fix the specific error word(s).
- Be thorough but respectful of the author's voice
- Return ONLY the JSON object, no other text

NOTE: Paragraphs that contain embedded images are marked with [IMAGE PRESENT: filename].
This means the image EXISTS in the document. Do not flag these as missing images.
Only flag an image reference as missing if there is no [IMAGE PRESENT] marker nearby.

NOTE: Table cells appear as [TABLE N][ROW R][CELL C] blocks between paragraphs.
Spelling, grammar, punctuation, and other mechanical errors in table cells CAN and
SHOULD be fixed directly — use target_type "table_cell" with the table_index,
row_index, and cell_index from the cell's coordinate tag. Math errors, consistency
issues, and date/year mismatches should still be comments (use the nearest paragraph
or the specific table cell). ALWAYS verify table math — add up line items and check
totals. Show your arithmetic in the comment.

DOCUMENT TEXT:
=============
{document_text}
============="""


TABLE_VERIFICATION_SYSTEM_PROMPT = """You are a numerical verification specialist. Your ONLY job is to check tables \
and numbers in a document for accuracy and consistency. You are not checking \
grammar, spelling, or prose quality — another reviewer handles that.

Focus exclusively on:
1. MATH VERIFICATION: Add up every column and row in every table. Flag any totals \
that don't match the sum of their parts. Show arithmetic ONLY for mismatches.
2. CROSS-TABLE CONSISTENCY: Compare figures between tables. If Table 3 shows \
Town Hall Priority 2 at $489,000 but Table 4 shows it at $509,500, flag the mismatch.
3. YEAR/DATE LABELS: Check EVERY table cell for year labels (e.g., "(2024 Dollars)" \
vs "(2026 Dollars)"). If the document uses one base year, flag EVERY cell that uses \
a different year — do NOT stop after the first mismatch. Scan ALL tables and flag \
ALL occurrences. Use the table cell coordinates from [TABLE N][ROW R][CELL C] tags.
4. TABLE-TO-TEXT CONSISTENCY: Compare table figures against values mentioned \
in the surrounding paragraphs. Flag any mismatches.

Return ONLY a JSON object with this structure:
{
    "table_comments": [
        {
            "paragraph_index": 0,
            "highlighted_text": "specific text near the issue",
            "comment": "concise finding"
        }
    ]
}

Rules:
- paragraph_index should be the nearest paragraph BEFORE the table in question
- highlighted_text should be a SHORT, specific phrase (e.g., a column header, a dollar \
amount, a year label) — NOT an entire paragraph
- ONLY show arithmetic when there IS an error — e.g., "$59,500 + $489,000 + $222,000 = \
$770,500, but the table shows $742,000". Do NOT list out correct math.
- Keep comments concise. State the problem and the evidence. No preambles.
- Do NOT duplicate findings that the prose reviewer would already catch
- If all tables check out perfectly with no issues, return {"table_comments": []}
- Return ONLY the JSON object, no other text"""


def build_table_verification_request(table_text: str) -> str:
    """
    Build the message for the focused table verification pass.

    This sends only the tables and their surrounding context — a much
    smaller payload than the full document — so Claude can focus entirely
    on numerical accuracy.
    """
    return f"""Verify all tables in the following document excerpt. Check every total, \
cross-reference figures between tables, and flag any year/date label inconsistencies.

Only include comments for actual issues. Show arithmetic only when a total is WRONG. \
Do not list out correct math — just report problems.

DOCUMENT TABLES AND CONTEXT:
=============================
{table_text}
============================="""


def call_claude(system_prompt: str, user_message: str) -> str:
    """
    Send a message to the Claude API and get a response.

    This is the core API call. The Anthropic Python SDK handles
    authentication, retries, and formatting for us.

    Includes:
    - A spinning progress indicator so you know it's still working
    - A configurable timeout (API_TIMEOUT seconds)
    - Clear error messages for common failure modes
    """
    import threading
    import time
    import httpx

    # Create the API client with an explicit timeout
    client = anthropic.Anthropic(
        timeout=httpx.Timeout(API_TIMEOUT, connect=30.0),
    )

    print(f"  Sending document to Claude for review...")
    print(f"  Using model: {MODEL}")
    print(f"  Timeout: {API_TIMEOUT}s — increase API_TIMEOUT in the script if needed")

    # --- Spinning progress indicator (runs in background) ---
    stop_spinner = threading.Event()
    start_time = time.time()

    def spinner():
        """Show a spinning animation so the user knows it's still working."""
        frames = ["⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏"]
        i = 0
        while not stop_spinner.is_set():
            elapsed = int(time.time() - start_time)
            mins, secs = divmod(elapsed, 60)
            time_str = f"{mins}m {secs:02d}s" if mins else f"{secs}s"
            print(f"\r  {frames[i % len(frames)]} Waiting for Claude... ({time_str})", end="", flush=True)
            i += 1
            stop_spinner.wait(0.15)
        print("\r" + " " * 60 + "\r", end="")  # Clear the spinner line

    spinner_thread = threading.Thread(target=spinner, daemon=True)
    spinner_thread.start()

    # --- Make the API call with error handling ---
    try:
        response = client.messages.create(
            model=MODEL,
            max_tokens=MAX_TOKENS,
            system=system_prompt,
            messages=[
                {
                    "role": "user",
                    "content": user_message,
                }
            ],
        )
    except anthropic.APITimeoutError:
        stop_spinner.set()
        spinner_thread.join()
        elapsed = int(time.time() - start_time)
        print(f"\n  ERROR: API call timed out after {elapsed}s.")
        print(f"  The document may be too long for a single request.")
        print(f"  Try increasing API_TIMEOUT in review_agent.py (currently {API_TIMEOUT}s).")
        sys.exit(1)
    except anthropic.APIConnectionError as e:
        stop_spinner.set()
        spinner_thread.join()
        print(f"\n  ERROR: Could not connect to the Claude API.")
        print(f"  Check your internet connection and try again.")
        print(f"  Details: {e}")
        sys.exit(1)
    except anthropic.AuthenticationError:
        stop_spinner.set()
        spinner_thread.join()
        print(f"\n  ERROR: Invalid API key.")
        print(f"  Check your .env file or ANTHROPIC_API_KEY environment variable.")
        print(f"  Get a new key at: https://console.anthropic.com/")
        sys.exit(1)
    except anthropic.RateLimitError:
        stop_spinner.set()
        spinner_thread.join()
        print(f"\n  ERROR: Rate limited by the API.")
        print(f"  You've sent too many requests. Wait a minute and try again.")
        sys.exit(1)
    except anthropic.APIStatusError as e:
        stop_spinner.set()
        spinner_thread.join()
        print(f"\n  ERROR: API returned an error (status {e.status_code}).")
        print(f"  Message: {e.message}")
        if e.status_code == 529:
            print(f"  The API is temporarily overloaded. Wait a moment and try again.")
        sys.exit(1)
    except KeyboardInterrupt:
        stop_spinner.set()
        spinner_thread.join()
        print(f"\n  Cancelled by user.")
        sys.exit(0)
    finally:
        stop_spinner.set()
        spinner_thread.join()

    # --- Process the response ---
    elapsed = round(time.time() - start_time, 1)

    # Extract the text from Claude's response
    result_text = ""
    for block in response.content:
        if block.type == "text":
            result_text += block.text

    # Show token usage and timing
    print(f"  Done in {elapsed}s")
    print(f"  Tokens used — Input: {response.usage.input_tokens:,}, "
          f"Output: {response.usage.output_tokens:,}")

    # Warn if the response was truncated (hit the max_tokens limit)
    if response.stop_reason == "max_tokens":
        print(f"\n  WARNING: Response was cut off — Claude hit the {MAX_TOKENS:,} token limit.")
        print(f"  The review may be incomplete. Increase MAX_TOKENS in review_agent.py.")

    return result_text


def parse_review_response(response_text: str) -> dict:
    """
    Parse Claude's JSON response into a Python dictionary.

    Claude should return clean JSON, but we handle edge cases
    where it might wrap the JSON in markdown code blocks or
    add explanatory text around it.

    Uses three strategies:
    1. Direct parse (response is clean JSON)
    2. Strip markdown code fences
    3. Find JSON object boundaries within surrounding text
    """
    # All strategies use strict=False to tolerate literal control characters
    # (tabs, etc.) in JSON strings — Claude sometimes copies tab-indented
    # headings verbatim into highlighted_text fields.
    text = response_text.strip()

    # Strategy 1: Direct parse
    try:
        return json.loads(text, strict=False)
    except json.JSONDecodeError:
        pass

    # Strategy 2: Strip markdown code block wrapper
    stripped = text
    if stripped.startswith("```json"):
        stripped = stripped[7:]
    elif stripped.startswith("```"):
        stripped = stripped[3:]
    if stripped.endswith("```"):
        stripped = stripped[:-3]
    stripped = stripped.strip()

    try:
        return json.loads(stripped, strict=False)
    except json.JSONDecodeError:
        pass

    # Strategy 3: Find the outermost JSON object in the text
    first_brace = text.find('{')
    last_brace = text.rfind('}')
    if first_brace != -1 and last_brace > first_brace:
        candidate = text[first_brace:last_brace + 1]
        try:
            return json.loads(candidate, strict=False)
        except json.JSONDecodeError:
            pass

    # All strategies failed
    print(f"\nERROR: Could not parse Claude's response as JSON.")
    print(f"  Response length: {len(response_text)} chars")
    print(f"\n  First 500 chars:\n  {response_text[:500]}")
    print(f"\n  Last 200 chars:\n  {response_text[-200:]}")
    sys.exit(1)


# ============================================================
# INTERACTIVE APPROVAL — Claude Code-style terminal review
# ============================================================

def _format_fix_location(fix: dict) -> str:
    """Format the location of a fix for display."""
    target_type = fix.get("target_type", "paragraph")
    if target_type == "table_cell":
        return (f"Table {fix.get('table_index', '?')}, "
                f"Row {fix.get('row_index', '?')}, "
                f"Cell {fix.get('cell_index', '?')}")
    return f"Paragraph {fix.get('paragraph_index', '?')}"


def _format_comment_location(comment: dict) -> str:
    """Format the location of a comment for display."""
    target_type = comment.get("target_type", "paragraph")
    if target_type == "table_cell":
        return (f"Table {comment.get('table_index', '?')}, "
                f"Row {comment.get('row_index', '?')}, "
                f"Cell {comment.get('cell_index', '?')}")
    return f"Paragraph {comment.get('paragraph_index', '?')}"


def show_diff(original: str, corrected: str, reason: str, index: int, total: int,
              location: str = ""):
    """
    Display a single proposed change with colored diff in the terminal.
    Shows the original text (red) and the proposed replacement (green),
    similar to how Claude Code shows proposed code edits.
    """
    print(f"\n{'─' * 60}")
    print(f"  Change {index}/{total}")
    if location:
        print(f"  Location: {location}")
    print(f"{'─' * 60}")
    print(f"  Reason: {reason}")
    print()

    if HAS_COLOR:
        print(f"  {Fore.RED}{Style.BRIGHT}- {original}{Style.RESET_ALL}")
        print(f"  {Fore.GREEN}{Style.BRIGHT}+ {corrected}{Style.RESET_ALL}")
    else:
        print(f"  - {original}")
        print(f"  + {corrected}")

    print()


def show_comment(highlighted: str, comment: str, index: int, total: int,
                 location: str = ""):
    """
    Display a proposed comment (question/flag for the author).
    """
    print(f"\n{'─' * 60}")
    print(f"  Comment {index}/{total}")
    if location:
        print(f"  Location: {location}")
    print(f"{'─' * 60}")

    if HAS_COLOR:
        print(f"  On: {Fore.CYAN}\"{highlighted}\"{Style.RESET_ALL}")
        print(f"  {Fore.YELLOW}{comment}{Style.RESET_ALL}")
    else:
        print(f"  On: \"{highlighted}\"")
        print(f"  {comment}")

    print()


def prompt_approval(item_type: str = "change") -> str:
    """
    Ask the user to accept, reject, or accept all remaining changes.
    Returns: 'y' (accept), 'n' (reject), 'a' (accept all), 's' (skip all)
    """
    while True:
        if HAS_COLOR:
            prompt = (
                f"  {Style.BRIGHT}Accept this {item_type}? "
                f"{Fore.GREEN}[y]{Style.RESET_ALL}es / "
                f"{Fore.RED}[n]{Style.RESET_ALL}o / "
                f"{Fore.GREEN}[a]{Style.RESET_ALL}ccept all / "
                f"{Fore.RED}[s]{Style.RESET_ALL}kip rest: "
            )
        else:
            prompt = f"  Accept this {item_type}? [y]es / [n]o / [a]ccept all / [s]kip rest: "

        choice = input(prompt).strip().lower()
        if choice in ("y", "n", "a", "s", "yes", "no"):
            return choice[0]
        print("  Please enter y, n, a, or s.")


def interactive_review(fixes: list[dict], comments: list[dict]) -> tuple[list[dict], list[dict]]:
    """
    Walk through each proposed change in the terminal and let the user
    accept or reject it, similar to Claude Code's edit approval flow.

    Returns:
        Tuple of (approved_fixes, approved_comments)
    """
    approved_fixes = []
    approved_comments = []
    accept_all_fixes = False
    accept_all_comments = False

    # --- Review fixes ---
    if fixes:
        print(f"\n{'=' * 60}")
        print(f"  PROPOSED FIXES ({len(fixes)} changes)")
        print(f"  Step through each one — accept or reject.")
        print(f"{'=' * 60}")

        for i, fix in enumerate(fixes, 1):
            if accept_all_fixes:
                approved_fixes.append(fix)
                continue

            show_diff(
                fix.get("original_text", ""),
                fix.get("corrected_text", ""),
                fix.get("reason", ""),
                i,
                len(fixes),
                location=_format_fix_location(fix),
            )
            choice = prompt_approval("fix")

            if choice == "y":
                approved_fixes.append(fix)
                print("  ✓ Accepted")
            elif choice == "a":
                approved_fixes.append(fix)
                accept_all_fixes = True
                print(f"  ✓ Accepted this and all remaining fixes")
            elif choice == "s":
                print(f"  ✗ Skipping this and all remaining fixes")
                break
            else:
                print("  ✗ Rejected")

    # --- Review comments ---
    if comments:
        print(f"\n{'=' * 60}")
        print(f"  PROPOSED COMMENTS ({len(comments)} items)")
        print(f"  These are questions/flags — include them in the doc?")
        print(f"{'=' * 60}")

        for i, comment in enumerate(comments, 1):
            if accept_all_comments:
                approved_comments.append(comment)
                continue

            show_comment(
                comment.get("highlighted_text", ""),
                comment.get("comment", ""),
                i,
                len(comments),
                location=_format_comment_location(comment),
            )
            choice = prompt_approval("comment")

            if choice == "y":
                approved_comments.append(comment)
                print("  ✓ Included")
            elif choice == "a":
                approved_comments.append(comment)
                accept_all_comments = True
                print(f"  ✓ Included this and all remaining comments")
            elif choice == "s":
                print(f"  ✗ Skipping this and all remaining comments")
                break
            else:
                print("  ✗ Excluded")

    return approved_fixes, approved_comments


def main():
    """Main entry point for the document review agent."""

    # --- Parse arguments ---
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    flags = [a for a in sys.argv[1:] if a.startswith("--")]

    interactive_mode = "--interactive" in flags or "-i" in sys.argv[1:]

    if len(args) < 1:
        print("Usage: python review_agent.py <path_to_document.docx> [--interactive]")
        print("\nModes:")
        print("  DEFAULT       — Changes saved as tracked changes in Word.")
        print("                  Use Word's Review tab to accept/reject each one.")
        print("  --interactive — Review each change in the terminal first.")
        print("                  Only approved changes are written to the document.")
        print("\nExample:")
        print("  python review_agent.py my_report.docx")
        print("  python review_agent.py my_report.docx --interactive")
        sys.exit(1)

    input_path = Path(args[0])

    if not input_path.exists():
        print(f"ERROR: File not found: {input_path}")
        sys.exit(1)

    if input_path.suffix.lower() != ".docx":
        print(f"ERROR: Expected a .docx file, got: {input_path.suffix}")
        sys.exit(1)

    # --- Check for API key ---
    if not os.environ.get("ANTHROPIC_API_KEY"):
        # Try loading from .env file
        env_path = Path(__file__).parent / ".env"
        if env_path.exists():
            for line in env_path.read_text().splitlines():
                if line.startswith("ANTHROPIC_API_KEY="):
                    os.environ["ANTHROPIC_API_KEY"] = line.split("=", 1)[1].strip()
                    break

    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("ERROR: ANTHROPIC_API_KEY not set.")
        print("\nTo fix this, either:")
        print("  1. Set the environment variable: export ANTHROPIC_API_KEY=your-key-here")
        print("  2. Create a .env file in this folder with: ANTHROPIC_API_KEY=your-key-here")
        print("\nGet your API key at: https://console.anthropic.com/")
        sys.exit(1)

    # --- Read the document ---
    mode_label = "INTERACTIVE" if interactive_mode else "WORD REVIEW"
    print(f"\n{'=' * 60}")
    print(f"  DOCUMENT REVIEW AGENT — {mode_label} MODE")
    print(f"{'=' * 60}")
    print(f"\n[1/5] Reading document: {input_path.name}")

    doc_text, block_map = extract_text_with_positions(str(input_path))
    word_count = len(doc_text.split())
    para_count = sum(1 for b in block_map if b.get("block_type") == "paragraph")
    cell_count = sum(1 for b in block_map if b.get("block_type") == "table_cell")
    print(f"  Found {para_count} paragraphs, {cell_count} table cells, ~{word_count} words")

    # --- Send to Claude for review (Pass 1: prose review) ---
    print(f"\n[2/6] Analyzing document with Claude (prose review)...")

    system_prompt = load_system_prompt()
    user_message = build_review_request(doc_text)
    response_text = call_claude(system_prompt, user_message)

    # --- Parse the review results ---
    print(f"\n[3/6] Processing prose review results...")

    review = parse_review_response(response_text)

    fixes = review.get("fixes", [])
    comments = review.get("comments", [])
    print(f"  Found {len(fixes)} fixes and {len(comments)} comments")

    # --- Pass 2: Table verification ---
    print(f"\n[4/6] Verifying tables and numbers (focused pass)...")

    table_text = extract_tables_with_context(str(input_path))
    if table_text.strip():
        try:
            table_message = build_table_verification_request(table_text)
            table_response_text = call_claude(TABLE_VERIFICATION_SYSTEM_PROMPT, table_message)

            # Log raw response for debugging
            log_path = input_path.parent / "table_verification_log.txt"
            try:
                with open(log_path, "w", encoding="utf-8") as f:
                    f.write("=== TABLE VERIFICATION RAW RESPONSE ===\n")
                    f.write(table_response_text)
                    f.write("\n\n=== TABLE TEXT SENT ===\n")
                    f.write(table_text)
                print(f"  Raw response logged to: {log_path.name}")
            except Exception:
                pass

            table_review = parse_review_response(table_response_text)
            table_comments = table_review.get("table_comments", [])

            if table_comments:
                print(f"  Found {len(table_comments)} table/numerical issues")
                for tc in table_comments:
                    comments.append({
                        "paragraph_index": tc.get("paragraph_index", 0),
                        "highlighted_text": tc.get("highlighted_text", ""),
                        "comment": f"[TABLE VERIFICATION] {tc.get('comment', '')}",
                    })
            else:
                print(f"  All tables verified — no numerical issues found")
        except Exception as e:
            print(f"  WARNING: Table verification failed: {e}")
            print(f"  Continuing with main review results only.")
    else:
        print(f"  No tables found in document — skipping table verification")

    # --- Normalize: promote mechanical comments to fixes ---
    fixes, comments = normalize_review_results(fixes, comments, block_map)
    print(f"  After normalization: {len(fixes)} fixes, {len(comments)} comments")

    # --- Interactive approval (if enabled) ---
    if interactive_mode:
        print(f"\n[5/6] Interactive review...")
        fixes, comments = interactive_review(fixes, comments)
        print(f"\n  Approved: {len(fixes)} fixes, {len(comments)} comments")
    else:
        print(f"\n[5/6] Writing all changes as tracked changes...")
        print(f"  Open the file in Word and use Review > Next Change to")
        print(f"  step through each one, clicking Accept or Reject.")

    # --- Apply changes to the document ---
    output_filename = input_path.stem + "_reviewed" + input_path.suffix
    output_path = input_path.parent / output_filename

    apply_edits_and_comments(
        input_path=str(input_path),
        output_path=str(output_path),
        fixes=fixes,
        comments=comments,
    )

    # --- Print summary ---
    print(f"\n[6/6] Review complete!")
    print(f"\n{'=' * 60}")
    print(f"  SUMMARY")
    print(f"{'=' * 60}")
    print(f"\n  {review.get('summary', 'No summary provided.')}")
    print(f"\n  Fixes applied: {len(fixes)}")
    print(f"  Comments added: {len(comments)}")
    print(f"\n  Reviewed file saved to: {output_path}")

    if not interactive_mode:
        print(f"\n  HOW TO REVIEW IN WORD:")
        print(f"  1. Open {output_filename} in Microsoft Word")
        print(f"  2. Go to the Review tab")
        print(f"  3. Click 'Next' to step through each change")
        print(f"  4. Click 'Accept' or 'Reject' for each one")
        print(f"  5. Comments appear in the margin — right-click to resolve")

    print(f"{'=' * 60}\n")


if __name__ == "__main__":
    main()
