# Document Review Agent — Development Log

## Project Overview

A Claude-powered agent that reviews Word documents (.docx), applying tracked changes for mechanical errors and Word comments for issues requiring author judgment. Has both a CLI (`review_agent.py`) and GUI (`review_app.py`) frontend.

### Architecture

```
system_prompt.txt          Claude's review instructions (behavioral rules)
        |
        v
review_agent.py (CLI)      Builds prompts, calls Claude API, parses JSON response
review_app.py   (GUI)      Same pipeline with Tkinter UI (mirrors CLI logic)
        |
        v
doc_utils.py               Core document manipulation:
                            - Text extraction (paragraphs + table cells)
                            - Tracked change application (del/ins XML)
                            - Comment anchoring (run splitting + range markers)
                            - Post-processing normalization
```

### Review Pipeline (both CLI and GUI)

1. **Extract** — `extract_text_with_positions()` walks the .docx XML body in document order, emits a unified `block_map` (paragraphs + table cells) and formatted text for Claude.
2. **Prose review** (Pass 1) — Full document text sent to Claude with `system_prompt.txt` as system prompt. Returns JSON with `fixes` (tracked changes) and `comments` (Word comments).
3. **Table verification** (Pass 2) — Tables + surrounding context sent to a separate Claude call focused on numerical accuracy. Returns `table_comments` merged into main comments list.
4. **Normalization** — `normalize_review_results()` inspects comments and promotes short mechanical corrections (spelling, tense, punctuation) to fixes when the model over-commented.
5. **Application** — `apply_edits_and_comments()` routes each fix/comment by `target_type` ("paragraph" or "table_cell") and writes tracked changes + Word comments to a `_reviewed.docx` copy.

### Key Data Structures

**Fix (JSON from Claude):**
```json
{
    "target_type": "paragraph" | "table_cell",
    "paragraph_index": 0,           // if paragraph
    "table_index": 0,               // if table_cell
    "row_index": 0,                 // if table_cell
    "cell_index": 0,                // if table_cell
    "original_text": "exact match",
    "corrected_text": "replacement",
    "reason": "why"
}
```

**Comment (JSON from Claude):**
```json
{
    "target_type": "paragraph" | "table_cell",
    "paragraph_index": 0,           // if paragraph
    "table_index": 0,               // if table_cell
    "row_index": 0,                 // if table_cell
    "cell_index": 0,                // if table_cell
    "highlighted_text": "phrase to highlight",
    "comment": "question or suggestion"
}
```

**Block map entry (from extraction):**
```json
{"block_type": "paragraph", "paragraph_index": 0, "index": 0, "text": "...", "images": []}
{"block_type": "table_cell", "table_index": 0, "row_index": 0, "cell_index": 0, "text": "..."}
```

---

## File Guide

### doc_utils.py (1148 lines)

Core document manipulation. All XML-level Word operations live here.

| Function | Lines | Purpose |
|---|---|---|
| `_detect_images_in_paragraph()` | ~23-50 | Find embedded images in paragraph XML |
| `_resolve_image_filenames()` | ~53-72 | Convert relationship IDs to filenames |
| `_extract_table_cells_text()` | ~75-108 | Extract per-cell entries with `[TABLE N][ROW R][CELL C]` coordinates. Deduplicates merged cells. |
| `extract_text_with_positions()` | ~110-185 | Main extraction. Walks body XML, builds unified block_map + formatted text. Returns `(text, block_map)`. |
| `extract_tables_with_context()` | ~188-260 | Focused extraction for table verification pass. Tables + N surrounding paragraphs. |
| `_make_tracked_deletion()` | ~263-300 | Create `<w:del>` XML element (strikethrough in Word) |
| `_make_tracked_insertion()` | ~303-340 | Create `<w:ins>` XML element (underlined in Word) |
| `_split_runs_at_match()` | ~343-455 | **Phase 2 core.** Split runs at character boundaries so target text occupies its own runs. Case-sensitive first, case-insensitive fallback. |
| `_find_sentence_containing()` | ~458-478 | Fallback: find sentence overlapping with target words |
| `_find_clause_containing()` | ~481-500 | Fallback: find clause (comma/semicolon-delimited) overlapping target |
| `_add_comment()` | ~503-615 | Add Word comment with 4-level fallback: exact phrase → sentence → clause → whole paragraph. Uses `_split_runs_at_match()` for precision. |
| `_ensure_comments_part()` | ~618-668 | Create/find `word/comments.xml` part |
| `_apply_multi_run_fix()` | ~671-760 | Tracked change when text spans multiple runs |
| `_preserve_whitespace()` | ~763-790 | Preserve leading/trailing whitespace from original in corrected text |
| `apply_fix_to_table_cell()` | ~793-850 | Apply tracked change inside a table cell. Reuses single-run + multi-run logic. |
| `_add_comment_to_table_cell()` | ~853-905 | Add comment anchored to text inside a table cell |
| `apply_edits_and_comments()` | ~908-1045 | Main entry point. Routes fixes/comments by `target_type` to paragraph or table cell handlers. |
| `normalize_review_results()` | ~1050-1148 | Post-processor: promotes mechanical comments to fixes using regex pattern matching |

### review_agent.py (731 lines)

CLI frontend. Prompts, API calls, interactive approval, pipeline orchestration.

| Section | Lines | Purpose |
|---|---|---|
| Config | ~63-80 | Model, max tokens, timeout, system prompt file |
| `build_review_request()` | ~92-170 | Prose review prompt with JSON format examples for both paragraph and table_cell targets |
| `TABLE_VERIFICATION_SYSTEM_PROMPT` | ~172-208 | System prompt for Pass 2 (numbers only) |
| `build_table_verification_request()` | ~211-228 | Pass 2 user message |
| `call_claude()` | ~231-353 | API call with spinner, timeout, error handling |
| `parse_review_response()` | ~356-379 | JSON parsing with markdown wrapper stripping |
| Interactive approval | ~384-529 | `show_diff()`, `show_comment()`, `interactive_review()` — terminal-based accept/reject flow with location display |
| `main()` | ~532-731 | Pipeline: extract → prose review → parse → table verification → normalize → interactive approval → apply → summary |

### review_app.py (703 lines)

GUI frontend (Tkinter). Mirrors review_agent.py logic with threading for UI responsiveness.

| Section | Lines | Purpose |
|---|---|---|
| Config | ~63-83 | Same as CLI + window appearance constants |
| `TABLE_VERIFICATION_SYSTEM_PROMPT` | ~85-122 | Duplicated from review_agent.py |
| `ReviewApp` class | ~124-675 | UI construction, file selection, background review thread |
| `_do_review()` | ~331-540 | Pipeline (same as CLI main, threaded) |
| `_build_review_request()` | ~542-610 | Same prompt as CLI |

### system_prompt.txt (140 lines)

Claude's behavioral instructions. Defines:
- What to fix directly (spelling, grammar, punctuation, tense, capitalization, whitespace)
- What to flag as comments (unclear meaning, missing info, factual verification, tone, structure)
- Cross-reference checks (TOC vs headings, naming consistency, image references)
- Numerical verification rules (math checks, cost consistency, date/year labels)
- Fix-vs-comment policy ("shorter than a sentence + no author judgment = fix")
- Table cell targeting instructions
- Comment highlighting precision guidance

---

## 2026-03-30 — Pipeline Refactoring

### Problem Statement

Three design gaps undermined review quality:
1. Tables were comment-only — spelling errors in table cells became comments instead of tracked changes
2. Comment anchoring was imprecise — highlighted the wrong text or entire paragraphs
3. Model over-commented — short mechanical corrections came back as comments

### Changes Made

#### Phase 1: Tables as first-class editable text

- **`_extract_table_cells_text()`** replaced `_extract_table_text()` — emits per-cell entries with `[TABLE N][ROW R][CELL C]` coordinates instead of row-level `[TABLE N START] Row 0: ...` blocks. Deduplicates merged cells by `id(cell._element)`.
- **`extract_text_with_positions()`** returns a unified `block_map` containing both `"paragraph"` and `"table_cell"` block types. Backward-compatible: paragraph entries still have `"index"` key alongside new `"paragraph_index"`.
- **`apply_fix_to_table_cell()`** — new function. Locates cell by (table_index, row_index, cell_index), iterates cell paragraphs, applies same single-run / multi-run tracked change logic as body paragraphs.
- **`_add_comment_to_table_cell()`** — new function. Locates cell, finds paragraph containing highlighted text, delegates to `_add_comment()`.
- **`apply_edits_and_comments()`** — extended to route by `target_type`. Fixes and comments can now target either paragraphs or table cells.
- **`extract_tables_with_context()`** — updated to use per-cell format.
- **Prompts** — all three files updated: JSON examples show both `target_type` variants; "Tables cannot be targeted by fixes" replaced with instructions for table cell targeting.
- **Interactive approval** — `show_diff()` and `show_comment()` now display location (Paragraph N or Table N, Row R, Cell C).

#### Phase 2: Character-accurate comment anchoring

- **`_split_runs_at_match()`** — new function. Splits runs at exact character boundaries so target text occupies its own dedicated runs. Case-sensitive match first, case-insensitive fallback. Preserves formatting via `copy.deepcopy()`.
- **`_add_comment()`** — rewritten with 4-level fallback chain:
  1. Exact phrase match via `_split_runs_at_match()` — character-precise
  2. Sentence-level match — finds enclosing sentence
  3. Clause-level match — finds enclosing comma/semicolon clause
  4. Full paragraph — last resort, with `WARNING` log
- **`_find_sentence_containing()`** and **`_find_clause_containing()`** — helper functions for fallback levels 2 and 3.
- Diagnostic logging at each fallback level so anchoring failures are traceable.

#### Phase 3: Fix-vs-comment normalization

- **`normalize_review_results()`** — post-processor that inspects each comment and promotes it to a fix when: highlighted_text is short (< 80 chars), comment text matches mechanical patterns (spelling, typo, tense, capitalization, punctuation, etc.), and a corrected form can be extracted (e.g., "should be 'X'").
- **Prompt tightening** — "When in doubt, flag it as a comment" replaced with: "Any correction shorter than a sentence that does not require author judgment should be a fix." Applied to system_prompt.txt and both frontend prompts.
- **Pipeline insertion** — `normalize_review_results()` called after all review passes complete and before interactive approval / application, in both CLI and GUI.

#### Bug fixes found during testing

- **Whitespace preservation** — `_preserve_whitespace()` added. Detects when the model's `corrected_text` drops trailing whitespace from `original_text` (e.g., `"System: "` → `"System:"`) and restores it. Prevents space between fix and following word from being eaten.
- **Case-sensitive comment anchoring** — `_split_runs_at_match()` changed to try case-sensitive match first. Fixes bug where `highlighted_text: "CMU Walls"` matched the earlier `"CMU walls"` (lowercase w) instead of the correct capitalized instance.
- **Year label prompt strengthening** — system_prompt.txt and TABLE_VERIFICATION_SYSTEM_PROMPT updated to say "check EVERY cell" and "flag ALL occurrences" for year label mismatches, not just the first one found.

### Known Limitations

- **Pre-existing tracked changes in source document** — python-docx's `.text` property skips `<w:delText>` elements (deleted text from prior tracked changes). If a source document has unaccepted tracked changes, the extraction sees only the "live" text, not the strikethrough. This means prior find-and-replace operations that haven't been accepted are invisible to the reviewer. Workaround: accept all tracked changes in the source before running the agent.
- **Nested tables** — Only top-level tables are extracted. Tables nested inside table cells are not traversed. Could be added with recursive extraction.
- **Spinner unicode on Windows** — The braille spinner characters (`⠋⠙⠹...`) fail on cp1252 console encoding. Non-blocking: the review completes successfully, only the spinner thread crashes.
- **Prompt duplication** — `build_review_request()` and `TABLE_VERIFICATION_SYSTEM_PROMPT` are duplicated between review_agent.py and review_app.py. Should be extracted into a shared module to prevent drift.

### Test Results (2026-03-30, large facility needs analysis)

- Document: 1023 paragraphs, 275-306 table cells, ~11,000 words
- Prose review: 13-17 fixes, 23-40 comments (varies by run)
- Table verification: 0 numerical issues
- Normalization: correctly promoted mechanical comments to fixes when present
- Comment anchoring: most comments anchored at exact phrase level; 4-6 fell back to sentence level; 2 fell back to whole paragraph (image markers and short headings)
- Whitespace preservation: verified working on "Estimating" → "Estimated" fix
- Case-sensitive anchoring: verified case-sensitive phrase matching now selects the correct instance when both casings appear
- Table math verification: confirmed grid format restored — verifier correctly identified a row total mismatch and a grand total mismatch in cost tables

### Additional bug fix: Table verification grid format

The per-cell format (`[TABLE N][ROW R][CELL C] value`) broke the table verification pass because the model could no longer see the table as a grid — each cell on its own line destroyed the column/row relationships needed for math.

**Fix:** Added `_extract_table_grid_text()` which renders tables in the original row-based grid format (`Row 0: cell1 | cell2 | cell3`). `extract_tables_with_context()` now uses the grid format (for the math verification pass), while `extract_text_with_positions()` continues using per-cell format (for the prose pass where targeted fixes need cell coordinates).

### Additional bug fix: Case-sensitive comment anchoring

`_split_runs_at_match()` was doing case-insensitive search only, so `highlighted_text: "CMU Walls"` matched the earlier `"CMU walls"` (lowercase w) instead of the correct capitalized instance.

**Fix:** Try case-sensitive match first; fall back to case-insensitive only if case-sensitive fails.

### Additional bug fix: Robust JSON parsing + better error reporting (2026-03-31)

The GUI showed "Could not parse Claude's response" — caused by two overlapping issues:

1. **Narrative preamble** — Claude returned a long analysis ("I'll analyze this document systematically...") BEFORE the JSON, wrapped in markdown fences. The old parser only stripped fences at the start/end of the response; it didn't handle narrative text before the JSON block.

2. **Literal tab character in JSON string** — Claude copied a tab-indented heading verbatim into `highlighted_text`: `"4.⇥Findings Per Building"`. JSON spec requires control characters U+0000–U+001F to be escaped (e.g., `\t`), so `json.loads()` in strict mode rejects the entire response.

**Fixes applied to both `review_app.py` and `review_agent.py`:**

1. **Three-strategy JSON extraction** — `_parse_response()` / `parse_review_response()` now tries:
   - Direct parse (clean JSON)
   - Strip markdown code fences and parse
   - Find outermost `{`…`}` boundaries in the text and parse the extracted substring
   This handles Claude occasionally prefixing with "Here is my review:" or wrapping in non-standard fences.

2. **`strict=False` on all `json.loads()` calls** — Tolerates literal control characters (tabs, etc.) in JSON strings. Without this, a single tab character in any `highlighted_text` or `original_text` field causes the entire parse to fail. Confirmed: the response that triggered the error parses successfully with `strict=False` + Strategy 3 (14 fixes, 21 comments extracted).

3. **Diagnostic logging on parse failure (GUI)** — When all three strategies fail, the raw response is written to `parse_error_log.txt` in the document's folder. The error message tells the user where to find it. This replaces the generic "try again" message with actionable info.

4. **Explicit `BadRequestError` handler (GUI)** — Credit exhaustion (`anthropic.BadRequestError` with "credit balance" in the message) now shows "API credit balance is too low" instead of a generic "API error (status 400)". Also added to the table verification API call so credit issues during the second pass surface clearly.
