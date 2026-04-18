"""
Document Utilities
==================
Helper functions for reading and writing Word documents (.docx).

This module handles:
- Extracting text from .docx files paragraph by paragraph
- Applying edits with tracked changes (so you can see what changed in Word)
- Adding review comments to specific text in the document
"""

import copy
import datetime
import re
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# Author name that appears in tracked changes and comments
REVIEWER_NAME = "Claude Review Agent"


def _detect_images_in_paragraph(para) -> list[str]:
    """
    Check if a paragraph's XML contains embedded images.

    Looks for <w:drawing> elements which wrap both inline and anchored
    images. Returns a list of image descriptions (filenames when available,
    otherwise generic labels).
    """
    images = []
    drawings = para._element.findall('.//' + qn('w:drawing'))
    for drawing in drawings:
        # Try to get the image filename from the blip element
        blips = drawing.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
        for blip in blips:
            embed_id = blip.get(qn('r:embed'))
            if embed_id:
                images.append(embed_id)
            else:
                images.append("embedded-image")
    # Also check for <v:imagedata> (legacy VML images in older docs)
    imagedata = para._element.findall('.//{urn:schemas-microsoft-com:vml}imagedata')
    for img in imagedata:
        rid = img.get(qn('r:id'))
        if rid:
            images.append(rid)
        else:
            images.append("legacy-image")
    return images


def _resolve_image_filenames(doc, relationship_ids: list[str]) -> list[str]:
    """
    Resolve relationship IDs (like rId8) to actual image filenames.

    Returns a list of filenames (e.g., ["image1.jpeg", "image5.png"]).
    Falls back to the relationship ID if the filename can't be resolved.
    """
    filenames = []
    for rid in relationship_ids:
        if rid in ("embedded-image", "legacy-image"):
            filenames.append(rid)
            continue
        try:
            rel = doc.part.rels[rid]
            target = rel.target_ref  # e.g., "media/image1.jpeg"
            filename = target.split("/")[-1] if "/" in target else target
            filenames.append(filename)
        except (KeyError, AttributeError):
            filenames.append(rid)
    return filenames


def _extract_table_cells_text(table, table_index: int) -> list[tuple[dict, str]]:
    """
    Extract individual table cells with coordinates for targeted editing.

    Returns a list of (block_dict, text_line) tuples — one per unique cell.
    Each block_dict contains the cell's coordinates so fixes and comments
    can target specific cells. The text_line is the formatted string sent
    to the reviewer for context.

    Merged cells are deduplicated by object identity so a merged region
    is emitted only once.
    """
    results = []
    seen_cells = set()

    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            # Skip merged cells we've already emitted
            cell_id = id(cell._element)
            if cell_id in seen_cells:
                continue
            seen_cells.add(cell_id)

            cell_text = cell.text.strip().replace('\n', ' | ')
            block = {
                "block_type": "table_cell",
                "table_index": table_index,
                "row_index": r_idx,
                "cell_index": c_idx,
                "text": cell_text,
            }
            text_line = f"[TABLE {table_index}][ROW {r_idx}][CELL {c_idx}] {cell_text}"
            results.append((block, text_line))

    return results


def _extract_table_grid_text(table, table_index: int) -> str:
    """
    Render a table as a grid for numerical verification.

    Unlike _extract_table_cells_text() which emits one line per cell (good for
    targeting fixes), this renders the table as a visual grid with rows and
    pipe-delimited columns. This layout lets the reviewer see column alignment,
    add up columns, and cross-check totals — critical for the math verification
    pass.

    Example output:
        [TABLE 3 START]
          Row 0: Priority 1 Costs | Priority 2 Costs | TOTALS
          Row 1: $ 59,500 | $ 489,000 | $ 742,000
        [TABLE 3 END]
    """
    lines = [f"[TABLE {table_index} START]"]
    for r_idx, row in enumerate(table.rows):
        cells = []
        for cell in row.cells:
            cell_text = cell.text.strip().replace('\n', ' | ')
            cells.append(cell_text)
        lines.append(f"  Row {r_idx}: {' | '.join(cells)}")
    lines.append(f"[TABLE {table_index} END]")
    return '\n'.join(lines)


def extract_text_with_positions(filepath: str) -> tuple[str, list[dict]]:
    """
    Read a .docx file and extract all paragraph and table cell text with position info.

    Walks the document body XML to preserve the correct ordering of paragraphs
    and tables as they appear in the document. Both paragraphs and individual
    table cells are included in the block map so the reviewer can target fixes
    and comments at either level.

    Also detects embedded images so the reviewer knows they exist.

    Returns:
        tuple of:
        - Full document text (paragraphs and table cells in document order)
        - Unified block map: list of dicts, each with "block_type" of
          "paragraph" or "table_cell" plus type-specific coordinates

    Example:
        text, block_map = extract_text_with_positions("report.docx")
    """
    doc = Document(filepath)
    block_map = []

    # Build lookup maps so we can match XML elements to python-docx objects
    # by walking the body in document order
    body = doc.element.body
    text_blocks = []  # Ordered list of text output lines

    # Pre-index python-docx paragraph and table objects by their XML elements
    para_elements = {}
    for i, para in enumerate(doc.paragraphs):
        para_elements[para._element] = i

    table_elements = {}
    for i, table in enumerate(doc.tables):
        table_elements[table._element] = i

    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'p' and child in para_elements:
            idx = para_elements[child]
            para = doc.paragraphs[idx]
            image_rids = _detect_images_in_paragraph(para)
            image_filenames_raw = _resolve_image_filenames(doc, image_rids) if image_rids else []
            # Deduplicate filenames while preserving order (Word can reuse
            # the same media file for visually different embedded images)
            seen = set()
            image_filenames = []
            for fn in image_filenames_raw:
                if fn not in seen:
                    seen.add(fn)
                    image_filenames.append(fn)
            block_map.append({
                "block_type": "paragraph",
                "paragraph_index": idx,
                "index": idx,  # backward compat alias
                "text": para.text,
                "images": image_filenames,
            })

            line = f"[Paragraph {idx}]"
            if image_filenames:
                img_list = ", ".join(image_filenames)
                line += f" [IMAGE PRESENT: {img_list}]"
            line += f" {para.text}"
            text_blocks.append(line)

        elif tag == 'tbl' and child in table_elements:
            t_idx = table_elements[child]
            table = doc.tables[t_idx]
            cell_entries = _extract_table_cells_text(table, t_idx)
            for cell_block, cell_line in cell_entries:
                block_map.append(cell_block)
                text_blocks.append(cell_line)

    full_text = '\n'.join(text_blocks) + '\n'

    return full_text, block_map


def extract_tables_with_context(filepath: str, context_paragraphs: int = 3) -> str:
    """
    Extract ONLY tables and their surrounding paragraphs from a .docx file.

    This produces a focused, compact text block for a dedicated table
    verification pass. Each table is shown with per-cell coordinate lines
    and a few paragraphs of context before and after so the reviewer can
    cross-check values mentioned in the body text against the table data.

    Args:
        filepath: Path to the .docx file
        context_paragraphs: Number of paragraphs to include before/after each table

    Returns:
        A string containing only tables and their surrounding context,
        ready to send to a focused numerical verification prompt.
    """
    doc = Document(filepath)

    # Build ordered list of body elements with their types
    para_elements = {}
    for i, para in enumerate(doc.paragraphs):
        para_elements[para._element] = i

    table_elements = {}
    for i, table in enumerate(doc.tables):
        table_elements[table._element] = i

    # Walk body in order, recording position of every element
    body_order = []  # list of ("para", idx) or ("table", idx)
    for child in doc.element.body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'p' and child in para_elements:
            body_order.append(("para", para_elements[child]))
        elif tag == 'tbl' and child in table_elements:
            body_order.append(("table", table_elements[child]))

    # Find which body positions contain tables, then collect context windows
    table_positions = [i for i, (typ, _) in enumerate(body_order) if typ == "table"]
    if not table_positions:
        return ""

    # Build set of body positions to include
    include_positions = set()
    for tpos in table_positions:
        for offset in range(-context_paragraphs, context_paragraphs + 1):
            pos = tpos + offset
            if 0 <= pos < len(body_order):
                include_positions.add(pos)

    # Build the output text
    blocks = []
    prev_included = False
    for pos in sorted(include_positions):
        typ, idx = body_order[pos]

        # Add separator if there's a gap
        if not prev_included and blocks:
            blocks.append("\n[...]\n")

        if typ == "para":
            para = doc.paragraphs[idx]
            blocks.append(f"[Paragraph {idx}] {para.text}")
        elif typ == "table":
            table = doc.tables[idx]
            # Use grid format for the verification pass — rows with
            # pipe-delimited columns let the reviewer see the table
            # as a grid, which is critical for adding up columns and
            # verifying totals.
            blocks.append(_extract_table_grid_text(table, idx))

        prev_included = True
        # Check if next position is also included
        if pos + 1 not in include_positions:
            prev_included = False

    return '\n'.join(blocks) + '\n'


def _make_tracked_deletion(run, original_text: str, author: str, date: str):
    """
    Create a tracked deletion element (shows as strikethrough in Word).

    IMPORTANT: The original_text parameter must be the ACTUAL text being
    deleted — not whatever is currently in the run. The run is used only
    to copy formatting (fonts, bold, etc.). This is critical because the
    run's text is often modified before this function is called.

    In Word's revision tracking, a deletion is represented by:
    <w:del w:author="..." w:date="...">
        <w:r><w:delText>deleted text</w:delText></w:r>
    </w:del>
    """
    del_element = OxmlElement("w:del")
    del_element.set(qn("w:id"), str(id(run)))  # Unique revision ID
    del_element.set(qn("w:author"), author)
    del_element.set(qn("w:date"), date)

    # Copy the run to preserve formatting, then replace text content
    # with a w:delText element containing the original text
    del_run = copy.deepcopy(run._element)

    # Remove all existing w:t elements
    for t_elem in del_run.findall(qn("w:t")):
        t_elem.getparent().remove(t_elem)

    # Remove any existing w:delText elements (from previous deep copies)
    for dt_elem in del_run.findall(qn("w:delText")):
        dt_elem.getparent().remove(dt_elem)

    # Add a single w:delText with the correct original text
    del_text = OxmlElement("w:delText")
    del_text.text = original_text
    del_text.set(qn("xml:space"), "preserve")
    del_run.append(del_text)

    del_element.append(del_run)
    return del_element


def _make_tracked_insertion(text: str, run_to_copy, author: str, date: str):
    """
    Create a tracked insertion element (shows as underlined/colored in Word).

    In Word's revision tracking, an insertion is represented by:
    <w:ins w:author="..." w:date="...">
        <w:r><w:t>new text</w:t></w:r>
    </w:ins>
    """
    ins_element = OxmlElement("w:ins")
    ins_element.set(qn("w:id"), str(id(text)))
    ins_element.set(qn("w:author"), author)
    ins_element.set(qn("w:date"), date)

    # Create a new run with the corrected text, copying formatting
    new_run = copy.deepcopy(run_to_copy._element)
    for t_elem in new_run.findall(qn("w:t")):
        t_elem.text = text
        t_elem.set(qn("xml:space"), "preserve")

    # If there's no text element, create one
    if not new_run.findall(qn("w:t")):
        t_elem = OxmlElement("w:t")
        t_elem.text = text
        t_elem.set(qn("xml:space"), "preserve")
        new_run.append(t_elem)

    ins_element.append(new_run)
    return ins_element


def _split_runs_at_match(paragraph, target_text: str):
    """
    Split runs so that target_text occupies its own contiguous run(s).

    Concatenates all run text, finds the exact match span (case-sensitive first,
    falling back to case-insensitive). Splits the first and last overlapping runs so
    the target text becomes isolated in dedicated runs. Preserves formatting
    by deep-copying run XML elements.

    Returns (first_match_run_idx, last_match_run_idx) in the paragraph's
    updated run list after splitting, or None if target text was not found.
    """
    para_elem = paragraph._element
    runs = para_elem.findall(qn("w:r"))
    if not runs:
        return None

    # Build text map — skip runs with no <w:t> elements
    run_info = []  # (run_element, text, start_offset)
    offset = 0
    for r in runs:
        t_elems = r.findall(qn("w:t"))
        run_text = "".join((t.text or "") for t in t_elems)
        run_info.append((r, run_text, offset))
        offset += len(run_text)

    full_text = "".join(info[1] for info in run_info)
    target = target_text.strip()

    # Try case-sensitive match first — this ensures "CMU Walls" matches
    # the capitalized instance, not an earlier "CMU walls" (lowercase).
    match_pos = full_text.find(target)
    if match_pos == -1:
        # Fall back to case-insensitive
        match_pos = full_text.lower().find(target.lower())
    if match_pos == -1:
        return None

    match_end = match_pos + len(target)

    # Find which runs overlap with the match
    first_idx = None
    last_idx = None
    for i, (r, rt, r_start) in enumerate(run_info):
        r_end = r_start + len(rt)
        if r_end > match_pos and r_start < match_end:
            if first_idx is None:
                first_idx = i
            last_idx = i

    if first_idx is None:
        return None

    # Track how many runs we insert so we can return correct final indices
    inserted_before = 0

    # Split the FIRST overlapping run if the match starts mid-run
    first_r, first_text, first_start = run_info[first_idx]
    split_at_start = match_pos - first_start
    if split_at_start > 0:
        # Text before the match stays in the original run
        before_text = first_text[:split_at_start]
        remain_text = first_text[split_at_start:]

        # Set original run to before_text
        for t_elem in first_r.findall(qn("w:t")):
            t_elem.text = before_text
            t_elem.set(qn("xml:space"), "preserve")

        # Create new run for the remainder (match start onward)
        new_run = copy.deepcopy(first_r)
        for t_elem in new_run.findall(qn("w:t")):
            t_elem.text = remain_text
            t_elem.set(qn("xml:space"), "preserve")
        first_r.addnext(new_run)

        # Update tracking: the match now starts at the new run
        inserted_before += 1
        # Rebuild run_info for accurate last-run splitting
        run_info[first_idx] = (first_r, before_text, first_start)
        run_info.insert(first_idx + 1, (new_run, remain_text, first_start + split_at_start))
        first_idx += 1
        if last_idx >= first_idx - 1:
            last_idx += 1

    # Split the LAST overlapping run if the match ends mid-run
    last_r, last_text, last_start = run_info[last_idx]
    split_at_end = match_end - last_start
    if split_at_end < len(last_text):
        # Text within match stays in the run
        match_part = last_text[:split_at_end]
        after_text = last_text[split_at_end:]

        # Set run to match_part only
        for t_elem in last_r.findall(qn("w:t")):
            t_elem.text = match_part
            t_elem.set(qn("xml:space"), "preserve")

        # Create new run for after_text
        after_run = copy.deepcopy(last_r)
        for t_elem in after_run.findall(qn("w:t")):
            t_elem.text = after_text
            t_elem.set(qn("xml:space"), "preserve")
        last_r.addnext(after_run)

    # Re-enumerate runs to get final indices
    final_runs = para_elem.findall(qn("w:r"))
    final_first = None
    final_last = None
    # The match runs are between first_r and last_r (inclusive) in the XML
    for i, r in enumerate(final_runs):
        if r is run_info[first_idx][0]:
            final_first = i
        if r is run_info[last_idx][0]:
            final_last = i

    if final_first is not None and final_last is not None:
        return (final_first, final_last)
    return None


def _find_sentence_containing(full_text: str, target: str) -> str | None:
    """
    Find the sentence in full_text that contains any words from target.

    Splits on sentence-ending punctuation (.!?) and returns the first
    sentence that contains a substantial overlap with the target words.
    Returns None if no sentence matches.
    """
    sentences = re.split(r'(?<=[.!?])\s+', full_text)
    target_lower = target.strip().lower()
    target_words = set(target_lower.split())

    for sentence in sentences:
        sentence_lower = sentence.lower()
        sentence_words = set(sentence_lower.split())
        # Match if at least half the target words appear in this sentence
        overlap = target_words & sentence_words
        if len(overlap) >= max(1, len(target_words) // 2):
            return sentence.strip()
    return None


def _find_clause_containing(full_text: str, target: str) -> str | None:
    """
    Find the clause (comma/semicolon-delimited segment) that contains
    the most overlap with target words. Returns None if no clause matches.
    """
    clauses = re.split(r'[,;]\s*', full_text)
    target_lower = target.strip().lower()
    target_words = set(target_lower.split())

    best_clause = None
    best_overlap = 0
    for clause in clauses:
        clause_lower = clause.lower()
        clause_words = set(clause_lower.split())
        overlap = len(target_words & clause_words)
        if overlap > best_overlap:
            best_overlap = overlap
            best_clause = clause.strip()

    if best_clause and best_overlap >= max(1, len(target_words) // 2):
        return best_clause
    return None


def _add_comment(doc, paragraph, start_text: str, comment_text: str,
                 author: str, date: str, comment_id: int):
    """
    Add a comment to a specific piece of text in a paragraph.

    Word comments work by:
    1. Adding a <w:comment> element to the comments part
    2. Adding <w:commentRangeStart> and <w:commentRangeEnd> markers in the paragraph
    3. Adding a <w:commentReference> to show where the comment is anchored

    When start_text is provided, this function splits runs at exact character
    boundaries so that the comment range markers wrap only the target text.
    Uses a fallback chain: exact phrase → sentence → clause → whole paragraph.
    """
    # Get or create the comments part, and always reuse the SAME element object.
    if not hasattr(doc, '_comments_element') or doc._comments_element is None:
        _ensure_comments_part(doc)

    comments_elem = doc._comments_element

    comment_elem = OxmlElement("w:comment")
    comment_elem.set(qn("w:id"), str(comment_id))
    comment_elem.set(qn("w:author"), author)
    comment_elem.set(qn("w:date"), date)
    comment_elem.set(qn("w:initials"), "CRA")  # Claude Review Agent

    # Add the comment text as a paragraph inside the comment
    comment_para = OxmlElement("w:p")
    comment_run = OxmlElement("w:r")
    comment_t = OxmlElement("w:t")
    comment_t.text = comment_text
    comment_t.set(qn("xml:space"), "preserve")
    comment_run.append(comment_t)
    comment_para.append(comment_run)
    comment_elem.append(comment_para)
    comments_elem.append(comment_elem)

    # Build the range markers
    range_start = OxmlElement("w:commentRangeStart")
    range_start.set(qn("w:id"), str(comment_id))

    range_end = OxmlElement("w:commentRangeEnd")
    range_end.set(qn("w:id"), str(comment_id))

    ref_run = OxmlElement("w:r")
    ref_elem = OxmlElement("w:commentReference")
    ref_elem.set(qn("w:id"), str(comment_id))
    ref_run.append(ref_elem)

    para_elem = paragraph._element

    # --- Fallback chain for precise anchoring ---
    placed = False
    if start_text and start_text.strip():
        full_text = paragraph.text or ""

        # Level 1: Exact phrase match with run splitting
        split_result = _split_runs_at_match(paragraph, start_text)
        if split_result is not None:
            first_idx, last_idx = split_result
            runs = para_elem.findall(qn("w:r"))
            runs[first_idx].addprevious(range_start)
            runs[last_idx].addnext(range_end)
            range_end.addnext(ref_run)
            placed = True

        # Level 2: Sentence-level match
        if not placed:
            sentence = _find_sentence_containing(full_text, start_text)
            if sentence:
                split_result = _split_runs_at_match(paragraph, sentence)
                if split_result is not None:
                    first_idx, last_idx = split_result
                    runs = para_elem.findall(qn("w:r"))
                    runs[first_idx].addprevious(range_start)
                    runs[last_idx].addnext(range_end)
                    range_end.addnext(ref_run)
                    placed = True
                    print(f"  NOTE: Comment anchor fell back to sentence-level for: "
                          f"\"{start_text[:40]}...\"")

        # Level 3: Clause-level match
        if not placed:
            clause = _find_clause_containing(full_text, start_text)
            if clause:
                split_result = _split_runs_at_match(paragraph, clause)
                if split_result is not None:
                    first_idx, last_idx = split_result
                    runs = para_elem.findall(qn("w:r"))
                    runs[first_idx].addprevious(range_start)
                    runs[last_idx].addnext(range_end)
                    range_end.addnext(ref_run)
                    placed = True
                    print(f"  NOTE: Comment anchor fell back to clause-level for: "
                          f"\"{start_text[:40]}...\"")

    # Level 4: Whole paragraph (last resort)
    if not placed:
        if start_text and start_text.strip():
            print(f"  WARNING: Comment anchor fell back to whole paragraph. "
                  f"Target: \"{start_text[:50]}...\", "
                  f"Paragraph: \"{(paragraph.text or '')[:50]}...\"")
        if len(para_elem) > 0:
            para_elem.insert(0, range_start)
            para_elem.append(range_end)
            para_elem.append(ref_run)
        else:
            para_elem.append(range_start)
            para_elem.append(range_end)
            para_elem.append(ref_run)


def _ensure_comments_part(doc):
    """
    Ensure the document has a comments XML part.

    Word stores comments in a separate XML part (word/comments.xml).
    python-docx doesn't create this by default, so we add it manually.
    """
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI

    comments_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '</w:comments>'
    )

    # Check if comments part already exists
    for rel in doc.part.rels.values():
        if "comments" in rel.reltype:
            # Parse existing comments element and store references
            from lxml import etree
            part_blob = rel.target_part.blob
            comments_elem = etree.fromstring(part_blob)
            doc._comments_element = comments_elem
            doc._comments_part = rel.target_part
            return comments_elem

    # Create new comments part
    comments_part = Part(
        PackURI("/word/comments.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        comments_xml.encode("utf-8"),
        doc.part.package,
    )

    # Add relationship
    doc.part.relate_to(
        comments_part,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
    )

    # Parse and return the comments element for adding to
    from lxml import etree
    comments_elem = etree.fromstring(comments_xml.encode("utf-8"))

    # Store reference for later use
    doc._comments_element = comments_elem
    doc._comments_part = comments_part

    return comments_elem


def _apply_multi_run_fix(paragraph, original: str, corrected: str,
                         author: str, date: str) -> bool:
    """
    Apply a tracked change when the original text spans multiple runs.

    Word often splits a single sentence across several <w:r> elements
    (e.g. due to spell-check, formatting marks, or edit history). When the
    text we want to replace straddles a run boundary, we can't just edit
    one run. Instead we:

    1. Walk the runs to find which ones contain the matched text
    2. Delete the content from those runs (tracked deletion)
    3. Insert the corrected text as a tracked insertion

    Returns True if the fix was applied, False if it couldn't be done.
    """
    runs = paragraph.runs
    if not runs:
        return False

    # Build a map of cumulative text positions to runs
    # Example: runs = ["Hello ", "wor", "ld!"]
    #   positions: [(0, 6, run0), (6, 9, run1), (9, 12, run2)]
    positions = []
    offset = 0
    for run in runs:
        text = run.text or ""
        positions.append((offset, offset + len(text), run))
        offset += len(text)

    full_text = paragraph.text
    match_start = full_text.find(original)
    if match_start == -1:
        return False
    match_end = match_start + len(original)

    # Find which runs overlap with the matched text
    affected_runs = []
    for start, end, run in positions:
        if end > match_start and start < match_end:
            affected_runs.append((start, end, run))

    if not affected_runs:
        return False

    # Use the first affected run as the formatting template
    template_run = affected_runs[0][2]

    # For each affected run, figure out what part of its text is inside
    # the match vs outside (before/after)
    first_start, first_end, first_run = affected_runs[0]
    last_start, last_end, last_run = affected_runs[-1]

    # Text before the match in the first affected run
    before_text = (first_run.text or "")[:match_start - first_start]
    # Text after the match in the last affected run
    after_text = (last_run.text or "")[match_end - last_start:]

    # Step 1: Set the first run to just the "before" text
    first_run.text = before_text

    # Step 2: Remove the middle runs entirely (between first and last)
    for _, _, run in affected_runs[1:-1]:
        run._element.getparent().remove(run._element)

    # Step 3: If last run is different from first, remove it too
    # (we'll reconstruct the "after" text as a new run)
    if last_run is not first_run:
        last_run._element.getparent().remove(last_run._element)

    # Step 4: Create tracked deletion of original text
    # Pass original text explicitly — template_run.text has been modified
    del_elem = _make_tracked_deletion(template_run, original, author, date)

    # Step 5: Create tracked insertion of corrected text
    ins_elem = _make_tracked_insertion(corrected, template_run, author, date)

    # Step 6: Create a run for the "after" text (if any)
    if after_text:
        after_run_elem = copy.deepcopy(template_run._element)
        for t_elem in after_run_elem.findall(qn("w:t")):
            t_elem.text = after_text
            t_elem.set(qn("xml:space"), "preserve")
        first_run._element.addnext(after_run_elem)
        first_run._element.addnext(ins_elem)
        first_run._element.addnext(del_elem)
    else:
        first_run._element.addnext(ins_elem)
        first_run._element.addnext(del_elem)

    return True


def _preserve_whitespace(original: str, corrected: str) -> str:
    """
    Preserve leading/trailing whitespace from the original text in the
    corrected text.

    The model sometimes returns corrected_text without the trailing space
    that was present in original_text (e.g., "System: " → "System:").
    If accepted, the space between the fix and the next word gets eaten.
    This function copies any leading/trailing whitespace from the original
    onto the corrected text to prevent that.
    """
    if not original or not corrected:
        return corrected

    # Detect leading whitespace in original that's missing from corrected
    orig_leading = len(original) - len(original.lstrip())
    corr_leading = len(corrected) - len(corrected.lstrip())
    if orig_leading > 0 and corr_leading == 0:
        corrected = original[:orig_leading] + corrected

    # Detect trailing whitespace in original that's missing from corrected
    orig_trailing = len(original) - len(original.rstrip())
    corr_trailing = len(corrected) - len(corrected.rstrip())
    if orig_trailing > 0 and corr_trailing == 0:
        corrected = corrected + original[len(original) - orig_trailing:]

    return corrected


def apply_fix_to_table_cell(
    doc,
    table_index: int,
    row_index: int,
    cell_index: int,
    original: str,
    corrected: str,
    author: str,
    date: str,
) -> bool:
    """
    Apply a tracked change inside a specific table cell.

    Table cells contain one or more paragraphs, each with runs. This function
    iterates the cell's paragraphs and applies the same single-run / multi-run
    tracked change logic used for body paragraphs.

    Returns True if the fix was applied, False otherwise.
    """
    if table_index >= len(doc.tables):
        print(f"  WARNING: Table index {table_index} out of range, skipping fix.")
        return False

    table = doc.tables[table_index]
    if row_index >= len(table.rows):
        print(f"  WARNING: Row index {row_index} out of range in table {table_index}, skipping fix.")
        return False

    row = table.rows[row_index]
    if cell_index >= len(row.cells):
        print(f"  WARNING: Cell index {cell_index} out of range in table {table_index} row {row_index}, skipping fix.")
        return False

    cell = row.cells[cell_index]

    # Try each paragraph in the cell (cells can contain multiple paragraphs)
    for paragraph in cell.paragraphs:
        # Single-run fast path
        for run in paragraph.runs:
            if original in run.text:
                before = run.text[:run.text.index(original)]
                after = run.text[run.text.index(original) + len(original):]

                run.text = before

                del_elem = _make_tracked_deletion(run, original, author, date)
                ins_elem = _make_tracked_insertion(corrected, run, author, date)

                after_run = copy.deepcopy(run._element)
                for t_elem in after_run.findall(qn("w:t")):
                    t_elem.text = after
                    t_elem.set(qn("xml:space"), "preserve")

                run._element.addnext(after_run)
                run._element.addnext(ins_elem)
                run._element.addnext(del_elem)
                return True

        # Multi-run fallback
        if original in paragraph.text:
            if _apply_multi_run_fix(paragraph, original, corrected, author, date):
                return True

    print(f"  WARNING: Could not find \"{original[:30]}...\" in table {table_index} "
          f"row {row_index} cell {cell_index}")
    return False


def _add_comment_to_table_cell(
    doc,
    table_index: int,
    row_index: int,
    cell_index: int,
    highlighted_text: str,
    comment_text: str,
    author: str,
    date: str,
    comment_id: int,
):
    """
    Add a comment anchored to text inside a specific table cell.

    Locates the cell by coordinates, finds the paragraph containing the
    highlighted text (or the first paragraph if no match), and delegates
    to _add_comment() which handles run-level anchoring.
    """
    if table_index >= len(doc.tables):
        print(f"  WARNING: Table index {table_index} out of range, skipping comment.")
        return
    table = doc.tables[table_index]
    if row_index >= len(table.rows):
        print(f"  WARNING: Row index {row_index} out of range in table {table_index}, skipping comment.")
        return
    row = table.rows[row_index]
    if cell_index >= len(row.cells):
        print(f"  WARNING: Cell index {cell_index} out of range in table {table_index} row {row_index}, skipping comment.")
        return

    cell = row.cells[cell_index]

    # Find the paragraph containing the highlighted text, or use the first one
    target_para = cell.paragraphs[0] if cell.paragraphs else None
    if highlighted_text and highlighted_text.strip():
        target_lower = highlighted_text.strip().lower()
        for para in cell.paragraphs:
            if target_lower in para.text.lower():
                target_para = para
                break

    if target_para is not None:
        _add_comment(doc, target_para, highlighted_text, comment_text,
                     author, date, comment_id)


def apply_edits_and_comments(
    input_path: str,
    output_path: str,
    fixes: list[dict],
    comments: list[dict],
):
    """
    Apply fixes and comments to a Word document and save a new copy.

    This creates tracked changes for fixes (so you can accept/reject in Word)
    and adds comments for items that need your review.

    Args:
        input_path: Path to the original .docx file
        output_path: Path where the reviewed .docx will be saved
        fixes: List of fix dicts from Claude's review
        comments: List of comment dicts from Claude's review
    """
    doc = Document(input_path)
    now = datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
    comment_id_counter = 1

    # --- Apply fixes as tracked changes ---
    for fix in fixes:
        target_type = fix.get("target_type", "paragraph")
        original = fix.get("original_text", "")
        corrected = _preserve_whitespace(original, fix.get("corrected_text", ""))

        if target_type == "table_cell":
            apply_fix_to_table_cell(
                doc,
                fix.get("table_index", 0),
                fix.get("row_index", 0),
                fix.get("cell_index", 0),
                original, corrected, REVIEWER_NAME, now,
            )
            continue

        # Paragraph fix (default path)
        para_idx = fix.get("paragraph_index", 0)

        if para_idx >= len(doc.paragraphs):
            print(f"  WARNING: Paragraph index {para_idx} out of range, skipping fix.")
            continue

        paragraph = doc.paragraphs[para_idx]

        # Find the run containing the original text and apply tracked change
        applied = False
        for run in paragraph.runs:
            if original in run.text:
                # Split the run text around the match
                before = run.text[:run.text.index(original)]
                after = run.text[run.text.index(original) + len(original):]

                # Set the run to just the "before" text
                run.text = before

                # Create tracked deletion of original
                # Pass original text explicitly — run.text is now "before"
                del_elem = _make_tracked_deletion(run, original, REVIEWER_NAME, now)

                # Create tracked insertion of corrected text
                ins_elem = _make_tracked_insertion(corrected, run, REVIEWER_NAME, now)

                # Create a new run for the "after" text
                after_run = copy.deepcopy(run._element)
                for t_elem in after_run.findall(qn("w:t")):
                    t_elem.text = after
                    t_elem.set(qn("xml:space"), "preserve")

                # Insert elements after the current run
                run._element.addnext(after_run)
                run._element.addnext(ins_elem)
                run._element.addnext(del_elem)

                applied = True
                break

        # If we couldn't find the exact text in a single run, the text spans
        # multiple runs (Word splits text arbitrarily). Reconstruct runs to
        # apply a proper tracked change instead of falling back to a comment.
        if not applied and original in paragraph.text:
            applied = _apply_multi_run_fix(
                paragraph, original, corrected, REVIEWER_NAME, now
            )

        elif not applied:
            print(f"  WARNING: Could not find \"{original[:30]}...\" in paragraph {para_idx}")

    # --- Add review comments ---
    for comment in comments:
        target_type = comment.get("target_type", "paragraph")
        comment_text = comment.get("comment", "")

        if target_type == "table_cell":
            _add_comment_to_table_cell(
                doc,
                comment.get("table_index", 0),
                comment.get("row_index", 0),
                comment.get("cell_index", 0),
                comment.get("highlighted_text", ""),
                comment_text,
                REVIEWER_NAME, now,
                comment_id_counter,
            )
            comment_id_counter += 1
            continue

        # Paragraph comment (default path)
        para_idx = comment.get("paragraph_index", 0)

        if para_idx >= len(doc.paragraphs):
            print(f"  WARNING: Paragraph index {para_idx} out of range, skipping comment.")
            continue

        paragraph = doc.paragraphs[para_idx]

        _add_comment(
            doc, paragraph,
            comment.get("highlighted_text", ""),
            comment_text,
            REVIEWER_NAME, now,
            comment_id_counter
        )
        comment_id_counter += 1

    # --- Save the reviewed document ---
    # Update the comments XML part if we added comments
    if hasattr(doc, '_comments_element') and hasattr(doc, '_comments_part'):
        from lxml import etree
        doc._comments_part._blob = etree.tostring(
            doc._comments_element, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    doc.save(output_path)
    print(f"  Saved reviewed document to: {output_path}")


# --- Regex patterns for detecting mechanical corrections in comment text ---
_MECHANICAL_PATTERNS = [
    # "should be 'X'" or 'should be "X"' — captures the correction
    re.compile(r"""should be\s+['"](.+?)['"]""", re.IGNORECASE),
    # "change to 'X'" or "change this to 'X'"
    re.compile(r"""change\s+(?:this\s+)?to\s+['"](.+?)['"]""", re.IGNORECASE),
    # "'X' should be 'Y'" — captures Y
    re.compile(r"""['"].+?['"]\s+should be\s+['"](.+?)['"]""", re.IGNORECASE),
]

_MECHANICAL_KEYWORDS = re.compile(
    r"spell(?:ing|ed)|typo|misspell|"
    r"incorrect (?:tense|capitali[sz]ation|punctuation|spelling)|"
    r"wrong (?:tense|capitali[sz]ation|punctuation|spelling)|"
    r"missing (?:comma|period|semicolon|apostrophe|hyphen|space)|"
    r"extra (?:space|comma|period|semicolon)|"
    r"(?:capitali[sz]e|lowercase|uppercase)|"
    r"doubled word|repeated word|"
    r"subject.verb agreement|"
    r"singular.plural|"
    r"verb tense",
    re.IGNORECASE,
)


def normalize_review_results(
    fixes: list[dict],
    comments: list[dict],
    block_map: list[dict],
) -> tuple[list[dict], list[dict]]:
    """
    Convert mechanical comments into fixes when appropriate.

    Inspects each comment and promotes it to a fix when ALL of:
    1. The highlighted_text is short (< 80 chars, not a full sentence)
    2. The comment text indicates a mechanical issue (spelling, tense,
       punctuation, capitalization, whitespace)
    3. A corrected form can be extracted from the comment text
    4. No author judgment is needed (the correction is objective)

    Returns (updated_fixes, updated_comments) with promoted items moved
    from comments to fixes.
    """
    updated_fixes = list(fixes)
    updated_comments = []
    promoted_count = 0

    for comment in comments:
        highlighted = comment.get("highlighted_text", "")
        comment_text = comment.get("comment", "")

        # Skip if highlighted text is too long (likely not a simple mechanical fix)
        if not highlighted or len(highlighted) > 80:
            updated_comments.append(comment)
            continue

        # Skip if comment text doesn't match mechanical patterns
        if not _MECHANICAL_KEYWORDS.search(comment_text):
            updated_comments.append(comment)
            continue

        # Try to extract the corrected form from the comment text
        corrected = None
        for pattern in _MECHANICAL_PATTERNS:
            match = pattern.search(comment_text)
            if match:
                corrected = match.group(1)
                break

        if not corrected:
            updated_comments.append(comment)
            continue

        # Build a fix from this comment
        fix = {
            "target_type": comment.get("target_type", "paragraph"),
            "original_text": highlighted,
            "corrected_text": corrected,
            "reason": comment_text,
        }

        # Copy location coordinates
        if fix["target_type"] == "table_cell":
            fix["table_index"] = comment.get("table_index", 0)
            fix["row_index"] = comment.get("row_index", 0)
            fix["cell_index"] = comment.get("cell_index", 0)
        else:
            fix["paragraph_index"] = comment.get("paragraph_index", 0)

        updated_fixes.append(fix)
        promoted_count += 1
        print(f"  NORMALIZED: Comment promoted to fix -- "
              f"\"{highlighted}\" -> \"{corrected}\"")

    if promoted_count > 0:
        print(f"  Normalization: {promoted_count} comment(s) promoted to fixes")

    return updated_fixes, updated_comments
