#!/usr/bin/env python3
"""
Stage 2: Apply editorial review to DOCX.

Takes the original .docx + error JSON from Stage 1, inserts yellow highlights
and Word comments at precise character offsets using run-splitting, produces
the final reviewed .docx.

Usage:
    python apply_review.py [--config config.yaml]
"""

import argparse
import copy
import difflib
import json
import logging
import os
import re
import shutil
import sys
import tempfile
import unicodedata
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import yaml
from lxml import etree

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"


def wq(tag):
    return f"{{{W_NS}}}{tag}"


def rq(tag):
    return f"{{{R_NS}}}{tag}"


def mq(tag):
    return f"{{{M_NS}}}{tag}"


# ---------------------------------------------------------------------------
# Normalization
# ---------------------------------------------------------------------------

def normalize_text(text):
    text = unicodedata.normalize("NFC", text)
    text = text.replace("\u2018", "'").replace("\u2019", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = text.replace("\u00a0", " ")
    text = text.replace("\u2013", "-").replace("\u2014", "-")
    text = re.sub(r"\s+", " ", text).strip()
    return text


# ---------------------------------------------------------------------------
# Character-offset map builder
# ---------------------------------------------------------------------------

def build_char_map(paragraph_el):
    """
    Build flat_text and char_map for a <w:p> element.

    Returns:
        flat_text: str - concatenation of all run texts
        char_map: list of (run_element, offset_within_run) for each char
        text_runs: list of <w:r> elements that contain <w:t>
    """
    text_runs = []
    for r in paragraph_el.iter(wq("r")):
        # Skip runs that are inside commentReference (they have no real text)
        
        has_non_text = (r.find(wq("drawing")) is not None or
                        r.find(wq("pict")) is not None or
                        r.find(wq("object")) is not None)
        
        inside_math = False
        ancestor = r.getparent()
        while ancestor is not None:
            if ancestor.tag in (mq("oMath"), mq("oMathPara")):
                inside_math = True
                break
            ancestor = ancestor.getparent()
            
        if has_non_text or inside_math:
            continue

        t_els = r.findall(wq("t"))
        if t_els:
            text_runs.append(r)

    flat_text = ""
    char_map = []  # char_map[i] = (run_element, offset_in_run)

    for run in text_runs:
        run_text = ""
        for t_el in run.findall(wq("t")):
            run_text += (t_el.text or "")
        for offset, ch in enumerate(run_text):
            char_map.append((run, offset))
        flat_text += run_text

    return flat_text, char_map, text_runs


def get_run_text(run):
    """Get concatenated text from all <w:t> elements in a run."""
    return "".join(t.text or "" for t in run.findall(wq("t")))


def set_run_text(run, new_text):
    """Set text on the first <w:t> in a run, remove extras."""
    t_els = run.findall(wq("t"))
    if not t_els:
        t_el = etree.SubElement(run, wq("t"))
        t_els = [t_el]
    t_els[0].text = new_text
    if new_text and (new_text[0] == " " or new_text[-1] == " "):
        t_els[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for extra in t_els[1:]:
        run.remove(extra)


# ---------------------------------------------------------------------------
# Disambiguation
# ---------------------------------------------------------------------------

def find_all_occurrences(haystack, needle):
    """Find all start positions of needle in haystack."""
    positions = []
    start = 0
    while True:
        pos = haystack.find(needle, start)
        if pos == -1:
            break
        positions.append(pos)
        start = pos + 1
    return positions


def score_context(flat_text, match_pos, match_len, ctx_before, ctx_after):
    """Score a match by word overlap with context_before/context_after."""
    score = 0.0
    if ctx_before:
        actual_before = flat_text[max(0, match_pos - 80):match_pos].strip()
        ctx_words = set(ctx_before.lower().split())
        actual_words = set(actual_before.lower().split())
        if ctx_words:
            score += len(ctx_words & actual_words) / len(ctx_words)
    if ctx_after:
        actual_after = flat_text[match_pos + match_len:match_pos + match_len + 80].strip()
        ctx_words = set(ctx_after.lower().split())
        actual_words = set(actual_after.lower().split())
        if ctx_words:
            score += len(ctx_words & actual_words) / len(ctx_words)
    return score


def disambiguate_match(flat_text, quoted_text, ctx_before, ctx_after):
    """
    Find the best match position for quoted_text in flat_text.

    Returns (start_char, end_char_exclusive) or None if not found/ambiguous.
    """
    # Exact search first
    positions = find_all_occurrences(flat_text, quoted_text)
    needle_len = len(quoted_text)

    # If not found, try normalized
    if not positions:
        norm_flat = normalize_text(flat_text)
        norm_quoted = normalize_text(quoted_text)
        norm_positions = find_all_occurrences(norm_flat, norm_quoted)
        if not norm_positions:
            return None
        # Map normalized positions back to original
        # Build mapping: for each char in norm_flat, track original position
        orig_positions = _build_norm_to_orig_map(flat_text)
        positions = []
        for np in norm_positions:
            if np < len(orig_positions):
                orig_start = orig_positions[np]
                # Find the end in original text
                norm_end = np + len(norm_quoted)
                if norm_end <= len(orig_positions):
                    orig_end = orig_positions[norm_end - 1] + 1
                else:
                    orig_end = len(flat_text)
                positions.append(orig_start)
                needle_len = orig_end - orig_start

    if not positions:
        return None

    if len(positions) == 1:
        return (positions[0], positions[0] + needle_len)

    # Multiple matches — disambiguate with context
    if not ctx_before and not ctx_after:
        log.warning("Multiple matches (%d) for quoted_text with no context — skipping",
                    len(positions))
        return None

    best_pos = None
    best_score = -1.0
    scores = []
    for pos in positions:
        s = score_context(flat_text, pos, needle_len, ctx_before, ctx_after)
        scores.append(s)
        if s > best_score:
            best_score = s
            best_pos = pos

    # Check for tie
    top_count = sum(1 for s in scores if abs(s - best_score) < 0.001)
    if top_count > 1:
        log.warning("Tied disambiguation scores for %d matches — skipping",
                    top_count)
        return None

    if best_pos is None:
        return None

    return (best_pos, best_pos + needle_len)


def _build_norm_to_orig_map(original):
    """Map each char index in normalize_text(original) back to original char index."""
    norm = normalize_text(original)
    s = difflib.SequenceMatcher(None, norm, original)
    mapping = [-1] * len(norm)
    
    for tag, i1, i2, j1, j2 in s.get_opcodes():
        if tag == 'equal':
            for k in range(i2 - i1):
                mapping[i1 + k] = j1 + k
        elif tag == 'replace':
            for k in range(i2 - i1):
                if j1 < j2:
                    mapping[i1 + k] = min(j1 + int(k * (j2 - j1) / max(1, i2 - i1)), j2 - 1)
                else:
                    mapping[i1 + k] = j1
        elif tag == 'delete':
            for k in range(i2 - i1):
                mapping[i1 + k] = j1
                
    return mapping


# ---------------------------------------------------------------------------
# Run splitting
# ---------------------------------------------------------------------------

def clone_run_with_text(run, text):
    """Clone a <w:r> element, preserving rPr, but with new text."""
    allowed_tags = {wq("rPr"), wq("t")}
    for child in run:
        if child.tag not in allowed_tags:
            raise ValueError(f"Cannot split run with non-text child: {child.tag}")

    new_run = etree.Element(wq("r"))
    # Copy attributes
    for k, v in run.attrib.items():
        new_run.set(k, v)
    # Copy rPr
    rpr = run.find(wq("rPr"))
    if rpr is not None:
        new_run.append(copy.deepcopy(rpr))
    # Add text
    t_el = etree.SubElement(new_run, wq("t"))
    t_el.text = text
    if text and (text[0] == " " or text[-1] == " "):
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return new_run


def apply_highlight(run):
    """Add <w:highlight w:val="yellow"/> to a run's rPr."""
    rpr = run.find(wq("rPr"))
    if rpr is None:
        rpr = etree.SubElement(run, wq("rPr"))
        # Move rPr to be first child
        run.insert(0, rpr)
    # Check if highlight already exists
    existing = rpr.find(wq("highlight"))
    if existing is not None:
        existing.set(wq("val"), "yellow")
    else:
        hl = etree.SubElement(rpr, wq("highlight"))
        hl.set(wq("val"), "yellow")


def split_and_annotate(paragraph_el, errors_for_para, comment_id_start):
    """
    Apply run-splitting, highlighting, and comment markers for all errors
    in a single paragraph.

    errors_for_para: list of error dicts from the JSON
    comment_id_start: starting comment ID

    Returns:
        list of (comment_id, error_dict) for successfully applied errors
    """
    applied = []

    # Sort by descending start offset so splits don't invalidate earlier indices
    # We need to find positions first, then sort
    positioned_errors = []
    flat_text, char_map, text_runs = build_char_map(paragraph_el)

    if not flat_text:
        return applied

    for err in errors_for_para:
        # Sanitize context: ensure context fields don't overlap with quoted_text
        ctx_before = err.get("context_before", "") or ""
        ctx_after = err.get("context_after", "") or ""
        qt = err["quoted_text"]
        # If context_before IS the same as or contains quoted_text, clear it
        if ctx_before and (ctx_before.strip() == qt.strip() or qt in ctx_before):
            log.warning("Error %d: context_before overlaps quoted_text — clearing for disambiguation",
                        err["id"])
            ctx_before = ""
        # If context_after IS the same as or contains quoted_text, clear it
        if ctx_after and (ctx_after.strip() == qt.strip() or qt in ctx_after):
            log.warning("Error %d: context_after overlaps quoted_text — clearing for disambiguation",
                        err["id"])
            ctx_after = ""

        result = disambiguate_match(
            flat_text,
            qt,
            ctx_before,
            ctx_after,
        )
        if result is None:
            log.warning("SKIPPED error %d (para %d): could not locate quoted_text=%r",
                        err["id"], err["paragraph_index"], qt[:60])
            continue
        start_char, end_char = result
        positioned_errors.append((start_char, end_char, err))

    # Check for overlaps — keep the first error, drop any that overlap with it.
    # Sort ascending so earlier errors take priority.
    positioned_errors.sort(key=lambda x: x[0])
    kept = []
    last_end = -1
    for pe in positioned_errors:
        s, e, err_d = pe
        if s < last_end:  # this error starts inside the previous kept error
            log.warning("OVERLAP: error %d (para %d) [%d:%d] overlaps prior kept error "
                        "ending at %d — dropping overlapping error",
                        err_d["id"], err_d["paragraph_index"], s, e, last_end)
        else:
            kept.append(pe)
            last_end = e
    positioned_errors = kept

    # Process in DESCENDING order by start offset so splits don't invalidate later indices
    positioned_errors.sort(key=lambda x: x[0], reverse=True)

    # Assign comment IDs: enumerate in descending order so the first error in the
    # paragraph gets the lowest CID (ascending order matches ascending char offset).
    total = len(positioned_errors)
    # Map (start_char, end_char) → cid — descending list means index 0 = highest offset
    cid_map = {}
    for enum_idx, (sc, ec, _) in enumerate(positioned_errors):
        # positioned_errors[0] is the LAST (highest) span in the paragraph.
        # We want CIDs to go low→high for low→high offsets, so:
        cid_map[(sc, ec)] = comment_id_start + (total - 1 - enum_idx)

    for start_char, end_char, err in positioned_errors:
        cid = cid_map[(start_char, end_char)]

        # Rebuild char_map each time (prior splits changed the XML)
        flat_text, char_map, text_runs = build_char_map(paragraph_el)

        # Re-find the match position in the fresh flat_text.
        # Re-sanitize context to avoid self-referential context after any prior splits.
        _qt = err["quoted_text"]
        _ctx_before = err.get("context_before", "") or ""
        _ctx_after  = err.get("context_after", "") or ""
        if _ctx_before and (_ctx_before.strip() == _qt.strip() or _qt in _ctx_before):
            _ctx_before = ""
        if _ctx_after and (_ctx_after.strip() == _qt.strip() or _qt in _ctx_after):
            _ctx_after = ""
        result = disambiguate_match(
            flat_text,
            _qt,
            _ctx_before,
            _ctx_after,
        )
        if result is None:
            log.warning("SKIPPED error %d on re-search after prior splits", err["id"])
            continue

        start_char, end_char = result
        # end_char is exclusive (Python convention)

        if start_char >= len(char_map) or (end_char - 1) >= len(char_map):
            log.warning("SKIPPED error %d: char offset out of range", err["id"])
            continue

        start_run_el, start_offset = char_map[start_char]
        end_run_el, end_offset = char_map[end_char - 1]
        # end_offset is the offset of the LAST matched character (inclusive)

        # --- Split start_run if needed ---
        if start_offset > 0:
            run_text = get_run_text(start_run_el)
            before_text = run_text[:start_offset]
            after_text = run_text[start_offset:]
            new_before = clone_run_with_text(start_run_el, before_text)
            set_run_text(start_run_el, after_text)
            start_run_el.getparent().insert(
                list(start_run_el.getparent()).index(start_run_el),
                new_before)

        # --- Split end_run if needed ---
        # Re-get end_run text since it might be the same element as start_run
        end_run_text = get_run_text(end_run_el)
        # Recalculate end_offset if start_run == end_run and we just split
        if start_run_el is end_run_el and start_offset > 0:
            end_offset = end_offset - start_offset

        if (end_offset + 1) < len(end_run_text):
            keep_text = end_run_text[:end_offset + 1]
            after_text = end_run_text[end_offset + 1:]
            new_after = clone_run_with_text(end_run_el, after_text)
            set_run_text(end_run_el, keep_text)
            parent = end_run_el.getparent()
            idx = list(parent).index(end_run_el)
            parent.insert(idx + 1, new_after)

        # --- Identify all runs in the matched span ---
        # Rebuild to get current state
        _, _, current_runs = build_char_map(paragraph_el)
        try:
            start_idx = current_runs.index(start_run_el)
            end_idx = current_runs.index(end_run_el)
        except ValueError:
            log.warning("SKIPPED error %d: run reference lost after split", err["id"])
            continue

        # --- Apply highlight to matched runs ---
        for ri in range(start_idx, end_idx + 1):
            apply_highlight(current_runs[ri])

        # --- Insert comment markers ---
        parent = start_run_el.getparent()
        start_pos = list(parent).index(start_run_el)

        # commentRangeStart before start_run
        range_start = etree.Element(wq("commentRangeStart"))
        range_start.set(wq("id"), str(cid))
        parent.insert(start_pos, range_start)

        # commentRangeEnd after end_run
        end_pos = list(parent).index(end_run_el) + 1
        range_end = etree.Element(wq("commentRangeEnd"))
        range_end.set(wq("id"), str(cid))
        parent.insert(end_pos, range_end)

        # commentReference run after rangeEnd
        ref_run = etree.Element(wq("r"))
        ref_rpr = etree.SubElement(ref_run, wq("rPr"))
        ref_style = etree.SubElement(ref_rpr, wq("rStyle"))
        ref_style.set(wq("val"), "CommentReference")
        ref_el = etree.SubElement(ref_run, wq("commentReference"))
        ref_el.set(wq("id"), str(cid))
        ref_pos = list(parent).index(range_end) + 1
        parent.insert(ref_pos, ref_run)

        applied.append((cid, err))
        log.info("Applied comment %d to para %d: %r",
                 cid, err["paragraph_index"], err["quoted_text"][:50])

    return applied


# ---------------------------------------------------------------------------
# Comments XML generation
# ---------------------------------------------------------------------------

def build_comments_xml(applied_comments, author, initials):
    """Build word/comments.xml content."""
    nsmap = {
        "w": W_NS,
        "r": R_NS,
    }
    root = etree.Element(wq("comments"), nsmap=nsmap)
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    for cid, err in applied_comments:
        comment_el = etree.SubElement(root, wq("comment"))
        comment_el.set(wq("id"), str(cid))
        comment_el.set(wq("author"), author)
        comment_el.set(wq("date"), now)
        comment_el.set(wq("initials"), initials)

        # Paragraph 1: Error Type
        p1 = etree.SubElement(comment_el, wq("p"))
        r1 = etree.SubElement(p1, wq("r"))
        t1 = etree.SubElement(r1, wq("t"))
        t1.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t1.text = f"Error Type: {err['error_type']}"

        # Paragraph 2: Issue
        p2 = etree.SubElement(comment_el, wq("p"))
        r2 = etree.SubElement(p2, wq("r"))
        t2 = etree.SubElement(r2, wq("t"))
        t2.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t2.text = f"Issue: {err['issue']}"

        # Paragraph 3: Correction
        p3 = etree.SubElement(comment_el, wq("p"))
        r3 = etree.SubElement(p3, wq("r"))
        t3 = etree.SubElement(r3, wq("t"))
        t3.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t3.text = f"Correction: {err['correction']}"

    return root


# ---------------------------------------------------------------------------
# DOCX packaging
# ---------------------------------------------------------------------------

def unpack_docx(docx_path, dest_dir):
    """Extract .docx to dest_dir."""
    with zipfile.ZipFile(docx_path, "r") as z:
        z.extractall(dest_dir)


def check_idempotency(dest_dir):
    """Refuse to process a docx that already has comments."""
    comments_path = os.path.join(dest_dir, "word", "comments.xml")
    if os.path.exists(comments_path):
        log.error("Input file already contains word/comments.xml. "
                   "This tool must operate on the original unmodified .docx, "
                   "not a previously-reviewed output.")
        return False

    doc_path = os.path.join(dest_dir, "word", "document.xml")
    tree = etree.parse(doc_path)
    if tree.getroot().findall(f".//{wq('commentRangeStart')}"):
        log.error("Input file already contains commentRangeStart elements. "
                   "This tool must operate on the original unmodified .docx.")
        return False

    return True


def update_content_types(dest_dir):
    """Add comments.xml to [Content_Types].xml."""
    ct_path = os.path.join(dest_dir, "[Content_Types].xml")
    tree = etree.parse(ct_path)
    root = tree.getroot()

    # Check if already registered
    for override in root.findall(f"{{{CT_NS}}}Override"):
        if override.get("PartName") == "/word/comments.xml":
            return

    override = etree.SubElement(root, f"{{{CT_NS}}}Override")
    override.set("PartName", "/word/comments.xml")
    override.set("ContentType", COMMENTS_CT)

    tree.write(ct_path, xml_declaration=True, encoding="UTF-8", standalone=True)


def update_relationships(dest_dir):
    """Add comments relationship to word/_rels/document.xml.rels."""
    rels_path = os.path.join(dest_dir, "word", "_rels", "document.xml.rels")
    RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
    tree = etree.parse(rels_path)
    root = tree.getroot()

    # Check if already registered
    for rel in root.findall(f"{{{RELS_NS}}}Relationship"):
        if rel.get("Type") == COMMENTS_REL_TYPE:
            return

    # Find max rId
    max_id = 0
    for rel in root.findall(f"{{{RELS_NS}}}Relationship"):
        rid = rel.get("Id", "")
        m = re.match(r"rId(\d+)", rid)
        if m:
            max_id = max(max_id, int(m.group(1)))

    new_rel = etree.SubElement(root, f"{{{RELS_NS}}}Relationship")
    new_rel.set("Id", f"rId{max_id + 1}")
    new_rel.set("Type", COMMENTS_REL_TYPE)
    new_rel.set("Target", "comments.xml")

    tree.write(rels_path, xml_declaration=True, encoding="UTF-8", standalone=True)


def pack_docx(source_dir, output_path):
    """Re-pack directory into a .docx zip."""
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, dirs, files in os.walk(source_dir):
            for fn in files:
                full = os.path.join(root, fn)
                arcname = os.path.relpath(full, source_dir)
                zf.write(full, arcname)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Stage 2: Apply review to DOCX")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml")
    args = parser.parse_args()

    config_path = Path(args.config)
    if not config_path.exists():
        log.error("Config not found: %s", config_path)
        sys.exit(1)
    with open(config_path) as f:
        cfg = yaml.safe_load(f)

    base_dir = config_path.parent
    input_docx = base_dir / cfg["paths"]["input_docx"]
    output_docx = base_dir / cfg["paths"]["output_docx"]
    errors_json = base_dir / cfg["paths"]["errors_json"]
    author = cfg["review"]["author_name"]
    initials = cfg["review"]["author_initials"]

    if not input_docx.exists():
        log.error("Input DOCX not found: %s", input_docx)
        sys.exit(1)
    if not errors_json.exists():
        log.error("Error JSON not found: %s — run nvidia_review.py first", errors_json)
        sys.exit(1)
    if str(input_docx.resolve()) == str(output_docx.resolve()):
        log.error("Output path must differ from input path")
        sys.exit(1)

    with open(errors_json) as f:
        data = json.load(f)
    errors = data["errors"]
    log.info("Loaded %d errors from %s", len(errors), errors_json)

    # Unpack to temp dir
    tmp_dir = tempfile.mkdtemp(prefix="docx_review_", dir=str(base_dir))
    try:
        unpack_docx(str(input_docx), tmp_dir)

        # Idempotency check
        if not check_idempotency(tmp_dir):
            sys.exit(1)

        # Parse document.xml
        doc_path = os.path.join(tmp_dir, "word", "document.xml")
        tree = etree.parse(doc_path)
        doc_root = tree.getroot()
        body = doc_root.find(wq("body"))

        # Get all paragraphs (including inside tables etc)
        all_paras = list(body.iter(wq("p")))
        log.info("Document has %d <w:p> elements", len(all_paras))

        # Group errors by paragraph_index
        errors_by_para = {}
        for err in errors:
            pi = err["paragraph_index"]
            errors_by_para.setdefault(pi, []).append(err)

        # Process paragraphs
        all_applied = []
        next_cid = 1

        for para_idx, para_errors in sorted(errors_by_para.items()):
            if para_idx >= len(all_paras):
                log.warning("Paragraph index %d out of range (max %d) — skipping",
                            para_idx, len(all_paras) - 1)
                continue

            para_el = all_paras[para_idx]
            applied = split_and_annotate(para_el, para_errors, next_cid)
            all_applied.extend(applied)
            next_cid += len(applied)

        log.info("Applied %d comments total", len(all_applied))

        if not all_applied:
            log.warning("No comments were applied — output will be unchanged")

        # Write comments.xml
        comments_root = build_comments_xml(all_applied, author, initials)
        comments_path = os.path.join(tmp_dir, "word", "comments.xml")
        comments_tree = etree.ElementTree(comments_root)
        comments_tree.write(comments_path, xml_declaration=True,
                            encoding="UTF-8", standalone=True,
                            pretty_print=True)

        # Write updated document.xml
        tree.write(doc_path, xml_declaration=True, encoding="UTF-8",
                   standalone=True, pretty_print=True)

        # Update content types and relationships
        update_content_types(tmp_dir)
        update_relationships(tmp_dir)

        # Pack
        pack_docx(tmp_dir, str(output_docx))
        log.info("Output written to %s", output_docx)

    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    # Run validation
    print(f"\n{'='*60}")
    print(f"  Stage 2 Complete: {len(all_applied)} comments applied")
    print(f"  Output: {output_docx}")
    print(f"{'='*60}")

    for cid, err in all_applied:
        print(f"  [C{cid}] P{err['paragraph_index']} | {err['error_type']}")
        print(f"         {err['quoted_text'][:60]}")

    # Auto-run validator
    print("\nRunning validation...")
    from validate_review import validate
    ok = validate(str(output_docx), str(input_docx), errors)
    if not ok:
        log.error("Validation FAILED — check output carefully")
        sys.exit(1)
    print("Validation PASSED ✓")


if __name__ == "__main__":
    main()
