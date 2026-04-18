"""
Document Review Agent — Desktop App
====================================
A simple GUI app that lets anyone review Word documents with Claude.

No command prompt needed. Just:
1. Double-click to open
2. Click "Select Document" to pick a .docx file
3. Wait for Claude to review it
4. The reviewed copy opens automatically in Word

Note: Document text is sent to Anthropic's Claude API for review.
Do not use this tool for confidential, HR, legal, or client-restricted
documents without appropriate authorization.

Requirements (installed automatically by setup.bat):
    pip install anthropic python-docx
"""

import sys
import os
import threading
import time
import json
from pathlib import Path

# --- Check dependencies ---
def check_dependency(package_name, import_name=None):
    """Check if a package is installed, show a friendly message if not."""
    try:
        __import__(import_name or package_name)
        return True
    except ImportError:
        return False

missing = []
if not check_dependency("anthropic"):
    missing.append("anthropic")
if not check_dependency("python-docx", "docx"):
    missing.append("python-docx")

if missing:
    import tkinter as tk
    from tkinter import messagebox
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "Missing Packages",
        f"The following packages need to be installed:\n\n"
        f"  {', '.join(missing)}\n\n"
        f"Run setup.bat to install them, or open a command prompt and run:\n"
        f"  pip install {' '.join(missing)}"
    )
    sys.exit(1)

import anthropic
import httpx
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from doc_utils import extract_text_with_positions, extract_tables_with_context, apply_edits_and_comments, normalize_review_results


# ============================================================
# CONFIGURATION
# ============================================================

MODEL = "claude-sonnet-4-6"
MAX_TOKENS = 16384
API_TIMEOUT = 300
SYSTEM_PROMPT_FILE = "system_prompt.txt"

# Window appearance
WINDOW_TITLE = "Document Review Agent"
WINDOW_WIDTH = 620
WINDOW_HEIGHT = 520
BG_COLOR = "#1e1e2e"
FG_COLOR = "#cdd6f4"
ACCENT_COLOR = "#89b4fa"
SUCCESS_COLOR = "#a6e3a1"
ERROR_COLOR = "#f38ba8"
BUTTON_BG = "#313244"
BUTTON_ACTIVE = "#45475a"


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


class ReviewApp:
    """Main application window."""

    def __init__(self, root):
        self.root = root
        self.root.title(WINDOW_TITLE)
        self.root.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.root.minsize(450, 400)
        self.root.configure(bg=BG_COLOR)

        # Try to set the window icon (won't crash if missing)
        try:
            self.root.iconbitmap(Path(__file__).parent / "icon.ico")
        except Exception:
            pass

        self.selected_file = None
        self.reviewing = False

        self._build_ui()
        self._load_api_key()

    def _build_ui(self):
        """Build the application UI."""

        # --- Title ---
        title_frame = tk.Frame(self.root, bg=BG_COLOR)
        title_frame.pack(fill="x", padx=30, pady=(25, 5))

        tk.Label(
            title_frame, text="Document Review Agent",
            font=("Segoe UI", 18, "bold"), fg=ACCENT_COLOR, bg=BG_COLOR
        ).pack(anchor="w")

        tk.Label(
            title_frame,
            text="Select a Word document to review with Claude",
            font=("Segoe UI", 10), fg="#6c7086", bg=BG_COLOR
        ).pack(anchor="w", pady=(2, 0))

        # --- File selection area ---
        file_frame = tk.Frame(self.root, bg="#313244", highlightbackground="#45475a",
                              highlightthickness=1)
        file_frame.pack(fill="x", padx=30, pady=(20, 10))

        inner = tk.Frame(file_frame, bg="#313244")
        inner.pack(padx=20, pady=20)

        self.file_label = tk.Label(
            inner, text="No file selected",
            font=("Segoe UI", 11), fg="#6c7086", bg="#313244",
            wraplength=500
        )
        self.file_label.pack(pady=(0, 12))

        self.select_btn = tk.Button(
            inner, text="  Select Document (.docx)  ",
            font=("Segoe UI", 11), fg=FG_COLOR, bg=BUTTON_BG,
            activeforeground=FG_COLOR, activebackground=BUTTON_ACTIVE,
            relief="flat", cursor="hand2", bd=0, padx=16, pady=8,
            command=self._select_file
        )
        self.select_btn.pack()

        # --- Options ---
        options_frame = tk.Frame(self.root, bg=BG_COLOR)
        options_frame.pack(fill="x", padx=30, pady=(10, 5))

        self.open_when_done = tk.BooleanVar(value=True)
        tk.Checkbutton(
            options_frame, text="Open reviewed file in Word when done",
            variable=self.open_when_done,
            font=("Segoe UI", 10), fg=FG_COLOR, bg=BG_COLOR,
            selectcolor="#313244", activebackground=BG_COLOR,
            activeforeground=FG_COLOR
        ).pack(anchor="w")

        # --- Review button ---
        self.review_btn = tk.Button(
            self.root, text="  Review Document  ",
            font=("Segoe UI", 13, "bold"), fg="#1e1e2e", bg=ACCENT_COLOR,
            activeforeground="#1e1e2e", activebackground="#74c7ec",
            relief="flat", cursor="hand2", bd=0, padx=24, pady=10,
            command=self._start_review, state="disabled"
        )
        self.review_btn.pack(pady=(15, 10))

        # --- Progress area ---
        progress_frame = tk.Frame(self.root, bg=BG_COLOR)
        progress_frame.pack(fill="x", padx=30, pady=(5, 0))

        self.progress_bar = ttk.Progressbar(
            progress_frame, mode="indeterminate", length=560
        )

        self.status_label = tk.Label(
            progress_frame, text="",
            font=("Segoe UI", 10), fg="#6c7086", bg=BG_COLOR,
            wraplength=550, justify="left"
        )
        self.status_label.pack(anchor="w")

        # --- Results area ---
        self.results_frame = tk.Frame(self.root, bg=BG_COLOR)
        self.results_frame.pack(fill="both", expand=True, padx=30, pady=(5, 20))

        self.results_label = tk.Label(
            self.results_frame, text="",
            font=("Segoe UI", 10), fg=FG_COLOR, bg=BG_COLOR,
            wraplength=550, justify="left", anchor="nw"
        )
        self.results_label.pack(anchor="nw", fill="both")

    def _load_api_key(self):
        """Load API key from .env file or environment."""
        if os.environ.get("ANTHROPIC_API_KEY"):
            return

        env_path = Path(__file__).parent / ".env"
        if env_path.exists():
            for line in env_path.read_text().splitlines():
                line = line.strip()
                if line.startswith("ANTHROPIC_API_KEY=") and not line.endswith("your-key-here"):
                    os.environ["ANTHROPIC_API_KEY"] = line.split("=", 1)[1].strip()
                    return

        # No key found — show setup prompt
        self._set_status("API key not configured. See setup instructions.", ERROR_COLOR)

    def _select_file(self):
        """Open a file dialog to select a .docx file."""
        filepath = filedialog.askopenfilename(
            title="Select a Word Document",
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")]
        )
        if filepath:
            self.selected_file = Path(filepath)
            # Show just the filename, not full path
            display_name = self.selected_file.name
            if len(display_name) > 60:
                display_name = display_name[:57] + "..."
            self.file_label.config(text=f"Selected: {display_name}", fg=FG_COLOR)
            self.review_btn.config(state="normal")
            self.results_label.config(text="")
            self._set_status("")

    def _set_status(self, text, color=None):
        """Update the status message below the progress bar.

        Thread-safe: if called from a background thread, the update is
        marshalled to the main thread via root.after(). Direct widget
        mutation from a non-main thread can cause intermittent Tkinter
        crashes, so we always go through the event loop.
        """
        def _do_update():
            self.status_label.config(text=text, fg=color or "#6c7086")

        # Schedule on the main thread — safe to call from any thread
        try:
            self.root.after(0, _do_update)
        except RuntimeError:
            # Root has been destroyed (app closing); ignore
            pass

    def _start_review(self):
        """Start the review process in a background thread."""
        if self.reviewing:
            return

        if not os.environ.get("ANTHROPIC_API_KEY"):
            messagebox.showerror(
                "API Key Missing",
                "No API key found.\n\n"
                "Create a .env file in the app folder with:\n"
                "ANTHROPIC_API_KEY=sk-ant-your-key-here\n\n"
                "Get your key at: https://console.anthropic.com/"
            )
            return

        # --- Data-use warning ---
        # The document text is sent to Anthropic's API for review.
        # Staff must acknowledge this before each review to prevent
        # accidental submission of confidential or restricted material.
        proceed = messagebox.askokcancel(
            "Data Notice",
            "This tool sends the document's text content to Anthropic's "
            "Claude API for review.\n\n"
            "Do NOT use this tool for confidential, HR, legal, or "
            "client-restricted documents.\n\n"
            f"File: {self.selected_file.name}\n\n"
            "Press OK to proceed or Cancel to stop.",
            icon="warning",
        )
        if not proceed:
            return

        self.reviewing = True
        self.review_btn.config(state="disabled", text="  Reviewing...  ")
        self.select_btn.config(state="disabled")
        self.results_label.config(text="")
        self.progress_bar.pack(fill="x", pady=(0, 8))
        self.progress_bar.start(15)

        # Run the review in a background thread so the UI stays responsive
        thread = threading.Thread(target=self._do_review, daemon=True)
        thread.start()

    def _do_review(self):
        """Perform the actual document review (runs in background thread)."""
        try:
            # Step 1: Read the document
            self._set_status("Reading document...")
            doc_text, block_map = extract_text_with_positions(str(self.selected_file))
            word_count = len(doc_text.split())
            para_count = sum(1 for b in block_map if b.get("block_type") == "paragraph")
            cell_count = sum(1 for b in block_map if b.get("block_type") == "table_cell")
            self._set_status(f"Read {para_count} paragraphs, {cell_count} table cells (~{word_count} words). Sending to Claude...")

            # Step 2: Load system prompt
            prompt_path = Path(__file__).parent / SYSTEM_PROMPT_FILE
            if prompt_path.exists():
                system_prompt = prompt_path.read_text(encoding="utf-8")
            else:
                system_prompt = "You are a professional document editor. Review the document for errors."

            # Step 3: Build the review request
            user_message = self._build_review_request(doc_text)

            # Step 4: Call Claude API
            start_time = time.time()

            # Update status with elapsed time in a timer thread
            stop_timer = threading.Event()

            def update_timer():
                while not stop_timer.is_set():
                    elapsed = int(time.time() - start_time)
                    mins, secs = divmod(elapsed, 60)
                    time_str = f"{mins}m {secs:02d}s" if mins else f"{secs}s"
                    self._set_status(f"Claude is reviewing the document... ({time_str})")
                    stop_timer.wait(1)

            timer_thread = threading.Thread(target=update_timer, daemon=True)
            timer_thread.start()

            try:
                client = anthropic.Anthropic(
                    timeout=httpx.Timeout(API_TIMEOUT, connect=30.0),
                )
                response = client.messages.create(
                    model=MODEL,
                    max_tokens=MAX_TOKENS,
                    system=system_prompt,
                    messages=[{"role": "user", "content": user_message}],
                )
            except anthropic.APITimeoutError:
                elapsed = int(time.time() - start_time)
                self._finish_with_error(
                    f"The API call timed out after {elapsed}s.\n"
                    f"The document may be too long. Try a shorter document, or increase API_TIMEOUT in review_app.py."
                )
                return
            except anthropic.APIConnectionError:
                self._finish_with_error(
                    "Could not connect to the Claude API.\n"
                    "Check your internet connection and try again."
                )
                return
            except anthropic.AuthenticationError:
                self._finish_with_error(
                    "Invalid API key.\n"
                    "Check the ANTHROPIC_API_KEY value in the .env file in the app folder."
                )
                return
            except anthropic.RateLimitError:
                self._finish_with_error(
                    "Too many requests — the API is rate-limiting us.\n"
                    "Wait a minute and try again."
                )
                return
            except anthropic.BadRequestError as e:
                if "credit balance" in str(e).lower():
                    self._finish_with_error(
                        "API credit balance is too low.\n"
                        "Add credits at console.anthropic.com."
                    )
                else:
                    self._finish_with_error(f"API error (400): {e.message}")
                return
            except anthropic.APIStatusError as e:
                self._finish_with_error(f"API error (status {e.status_code}): {e.message}")
                return
            finally:
                stop_timer.set()
                timer_thread.join()

            elapsed = round(time.time() - start_time, 1)
            self._set_status(f"Response received in {elapsed}s. Processing changes...")

            # Step 5: Parse response
            result_text = ""
            for block in response.content:
                if block.type == "text":
                    result_text += block.text

            review = self._parse_response(result_text)
            if review is None:
                self._finish_with_error(
                    "Could not parse Claude's response as JSON.\n"
                    "The raw response has been saved to parse_error_log.txt\n"
                    "in the document's folder for debugging.\n\n"
                    "This can happen if Claude returned a narrative instead\n"
                    "of structured JSON. Please try again."
                )
                return

            fixes = review.get("fixes", [])
            comments = review.get("comments", [])

            # Step 6: Table verification pass
            self._set_status("Verifying tables and numbers (focused pass)...")
            table_text = extract_tables_with_context(str(self.selected_file))
            table_response = None
            table_pass_error = None
            if table_text.strip():
                start_time_t = time.time()
                stop_timer_t = threading.Event()

                def update_timer_t():
                    while not stop_timer_t.is_set():
                        elapsed_t = int(time.time() - start_time_t)
                        mins, secs = divmod(elapsed_t, 60)
                        time_str = f"{mins}m {secs:02d}s" if mins else f"{secs}s"
                        self._set_status(f"Verifying tables and numbers... ({time_str})")
                        stop_timer_t.wait(1)

                timer_thread_t = threading.Thread(target=update_timer_t, daemon=True)
                timer_thread_t.start()

                try:
                    table_response = client.messages.create(
                        model=MODEL,
                        max_tokens=MAX_TOKENS,
                        system=TABLE_VERIFICATION_SYSTEM_PROMPT,
                        messages=[{"role": "user", "content": self._build_table_verification_request(table_text)}],
                    )
                except anthropic.BadRequestError as e:
                    if "credit balance" in str(e).lower():
                        table_pass_error = "API credit balance too low — skipping table verification"
                    else:
                        table_pass_error = f"Bad request: {e.message}"
                    table_response = None
                except Exception as e:
                    # If table verification fails, continue with main review only
                    table_response = None
                    table_pass_error = str(e)
                finally:
                    stop_timer_t.set()
                    timer_thread_t.join()

                if table_response:
                    table_result_text = ""
                    for block in table_response.content:
                        if block.type == "text":
                            table_result_text += block.text

                    # Log the raw response for debugging
                    log_path = self.selected_file.parent / "table_verification_log.txt"
                    try:
                        with open(log_path, "w", encoding="utf-8") as f:
                            f.write("=== TABLE VERIFICATION RAW RESPONSE ===\n")
                            f.write(table_result_text)
                            f.write("\n\n=== TABLE TEXT SENT ===\n")
                            f.write(table_text)
                    except Exception:
                        pass  # Non-critical logging

                    table_review = self._parse_response(table_result_text)
                    if table_review:
                        table_comments = table_review.get("table_comments", [])
                        for tc in table_comments:
                            comments.append({
                                "paragraph_index": tc.get("paragraph_index", 0),
                                "highlighted_text": tc.get("highlighted_text", ""),
                                "comment": f"[TABLE VERIFICATION] {tc.get('comment', '')}",
                            })
                    else:
                        # JSON parse failed — add a diagnostic comment
                        comments.append({
                            "paragraph_index": 0,
                            "highlighted_text": "",
                            "comment": f"[TABLE VERIFICATION] Warning: Table verification ran but returned unparseable output. Check table_verification_log.txt for details.",
                        })
                elif table_pass_error:
                    comments.append({
                        "paragraph_index": 0,
                        "highlighted_text": "",
                        "comment": f"[TABLE VERIFICATION] Warning: Table verification API call failed: {table_pass_error}. Main review is unaffected.",
                    })
            # Step 7: Normalize — promote mechanical comments to fixes
            fixes, comments = normalize_review_results(fixes, comments, block_map)

            # Step 8: Apply changes
            self._set_status(f"Applying {len(fixes)} fixes and {len(comments)} comments...")

            output_filename = self.selected_file.stem + "_reviewed" + self.selected_file.suffix
            output_path = self.selected_file.parent / output_filename

            apply_edits_and_comments(
                input_path=str(self.selected_file),
                output_path=str(output_path),
                fixes=fixes,
                comments=comments,
            )

            # Step 8: Show results
            truncated = " (review may be incomplete)" if response.stop_reason == "max_tokens" else ""

            summary = review.get("summary", "Review complete.")
            total_tokens = response.usage.input_tokens + response.usage.output_tokens
            if table_text.strip() and table_response:
                total_tokens += table_response.usage.input_tokens + table_response.usage.output_tokens
            tokens = f"{total_tokens:,}"

            self._finish_success(
                summary=summary,
                fix_count=len(fixes),
                comment_count=len(comments),
                elapsed=elapsed,
                tokens=tokens,
                output_path=output_path,
                truncated=truncated,
            )

            # Open in Word if requested
            if self.open_when_done.get():
                os.startfile(str(output_path))

        except Exception as e:
            self._finish_with_error(f"Unexpected error: {str(e)}")

    def _build_review_request(self, document_text: str) -> str:
        """Build the prompt sent to Claude."""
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

    def _build_table_verification_request(self, table_text: str) -> str:
        """Build the prompt for the focused table verification pass."""
        return f"""Verify all tables in the following document excerpt. Check every total, \
cross-reference figures between tables, and flag any year/date label inconsistencies.

Only include comments for actual issues. Show arithmetic only when a total is WRONG. \
Do not list out correct math — just report problems.

DOCUMENT TABLES AND CONTEXT:
=============================
{table_text}
============================="""

    def _parse_response(self, response_text: str) -> dict | None:
        """Parse Claude's JSON response.

        Uses multiple strategies to extract JSON:
        1. Direct parse (response is clean JSON)
        2. Strip markdown code fences
        3. Find JSON object boundaries within surrounding text

        All strategies use strict=False to tolerate literal control characters
        (tabs, etc.) in JSON strings — Claude sometimes copies tab-indented
        headings verbatim into highlighted_text fields.
        """
        text = response_text.strip()

        # Strategy 1: Direct parse
        try:
            return json.loads(text, strict=False)
        except json.JSONDecodeError:
            pass

        # Strategy 2: Strip markdown code fences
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
        # Look for the first '{' and last '}' and try to parse that
        first_brace = text.find('{')
        last_brace = text.rfind('}')
        if first_brace != -1 and last_brace > first_brace:
            candidate = text[first_brace:last_brace + 1]
            try:
                return json.loads(candidate, strict=False)
            except json.JSONDecodeError:
                pass

        # All strategies failed — log the raw response for debugging
        try:
            log_path = self.selected_file.parent / "parse_error_log.txt"
            with open(log_path, "w", encoding="utf-8") as f:
                f.write("=== PARSE FAILURE — RAW RESPONSE ===\n")
                f.write(f"Response length: {len(response_text)} chars\n")
                f.write(f"First 200 chars: {response_text[:200]}\n")
                f.write(f"Last 200 chars: {response_text[-200:]}\n\n")
                f.write("=== FULL RESPONSE ===\n")
                f.write(response_text)
        except Exception:
            pass

        return None

    def _finish_success(self, summary, fix_count, comment_count, elapsed,
                        tokens, output_path, truncated):
        """Update UI to show successful completion."""
        self.root.after(0, lambda: self._update_success_ui(
            summary, fix_count, comment_count, elapsed, tokens,
            output_path, truncated
        ))

    def _update_success_ui(self, summary, fix_count, comment_count, elapsed,
                           tokens, output_path, truncated):
        """Update UI elements on the main thread."""
        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.reviewing = False
        self.review_btn.config(state="normal", text="  Review Document  ")
        self.select_btn.config(state="normal")

        self._set_status(f"Review complete in {elapsed}s ({tokens} tokens){truncated}", SUCCESS_COLOR)

        results = (
            f"Summary: {summary}\n\n"
            f"Fixes applied: {fix_count}  |  Comments added: {comment_count}\n\n"
            f"Saved to: {output_path.name}\n\n"
            f"Open in Word → Review tab → Next Change to step through edits."
        )
        self.results_label.config(text=results, fg=FG_COLOR)

    def _finish_with_error(self, message):
        """Update UI to show an error."""
        self.root.after(0, lambda: self._update_error_ui(message))

    def _update_error_ui(self, message):
        """Update UI elements on the main thread."""
        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.reviewing = False
        self.review_btn.config(state="normal", text="  Review Document  ")
        self.select_btn.config(state="normal")
        self._set_status(f"Error: {message}", ERROR_COLOR)


def main():
    root = tk.Tk()
    app = ReviewApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
