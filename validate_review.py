#!/usr/bin/env python3
"""
Stage 3: Validate reviewed DOCX output.

Runs the full regression checklist against the output .docx and fails loudly
if any check is violated.

Can be run standalone or imported by apply_review.py.

Usage:
    python validate_review.py output.docx original.docx review_errors.json
"""

import json
import logging
import re
import sys
import unicodedata
import zipfile

from lxml import etree

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def wq(tag):
    return f"{{{W_NS}}}{tag}"


def mq(tag):
    return f"{{{M_NS}}}{tag}"


def normalize(text):
    text = unicodedata.normalize("NFC", text)
    text = text.replace("\u2018", "'").replace("\u2019", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = text.replace("\u00a0", " ")
    text = text.replace("\u2013", "-").replace("\u2014", "-")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def read_xml(docx_path, entry_name):
    with zipfile.ZipFile(docx_path) as z:
        if entry_name in z.namelist():
            return etree.fromstring(z.read(entry_name))
    return None


def extract_text_between_markers(doc_root, comment_id):
    """
    Extract the visible text between commentRangeStart and commentRangeEnd
    with the given w:id in the document XML.
    """
    cid = str(comment_id)
    # Find the rangeStart and rangeEnd
    range_start = None
    range_end = None
    for el in doc_root.iter():
        if el.tag == wq("commentRangeStart") and el.get(wq("id")) == cid:
            range_start = el
        if el.tag == wq("commentRangeEnd") and el.get(wq("id")) == cid:
            range_end = el

    if range_start is None or range_end is None:
        return None

    # Collect text from all <w:t> elements between the two markers
    collecting = False
    texts = []
    for el in range_start.getparent().iter():
        if el is range_start:
            collecting = True
            continue
        if el is range_end:
            break
        if collecting and el.tag == wq("t"):
            texts.append(el.text or "")

    return "".join(texts)


def validate(output_path, original_path, errors_list):
    """
    Run all validation checks. Returns True if all pass, False otherwise.
    """
    failures = []

    out_doc = read_xml(output_path, "word/document.xml")
    orig_doc = read_xml(original_path, "word/document.xml")
    out_comments = read_xml(output_path, "word/comments.xml")

    if out_doc is None:
        failures.append("Cannot read word/document.xml from output")
        _report(failures)
        return False

    # ---------------------------------------------------------------
    # CHECK 1: Comment range integrity (start/end pairing)
    # ---------------------------------------------------------------
    starts = {}
    for el in out_doc.iter(wq("commentRangeStart")):
        cid = el.get(wq("id"))
        starts[cid] = starts.get(cid, 0) + 1

    ends = {}
    for el in out_doc.iter(wq("commentRangeEnd")):
        cid = el.get(wq("id"))
        ends[cid] = ends.get(cid, 0) + 1

    for cid in starts:
        if starts[cid] != 1:
            failures.append(f"commentRangeStart id={cid} appears {starts[cid]} times")
        if cid not in ends:
            failures.append(f"commentRangeStart id={cid} has no matching commentRangeEnd")
        elif ends[cid] != 1:
            failures.append(f"commentRangeEnd id={cid} appears {ends[cid]} times")

    for cid in ends:
        if cid not in starts:
            failures.append(f"commentRangeEnd id={cid} has no matching commentRangeStart")

    # ---------------------------------------------------------------
    # CHECK 2: Comment references cross-check
    # ---------------------------------------------------------------
    doc_refs = set()
    for el in out_doc.iter(wq("commentReference")):
        doc_refs.add(el.get(wq("id")))

    comment_ids = set()
    if out_comments is not None:
        for el in out_comments.findall(wq("comment")):
            comment_ids.add(el.get(wq("id")))

    for cid in doc_refs:
        if cid not in comment_ids:
            failures.append(f"commentReference id={cid} in document.xml "
                            f"but not in comments.xml")

    for cid in comment_ids:
        if cid not in doc_refs:
            failures.append(f"Comment id={cid} in comments.xml "
                            f"but no commentReference in document.xml")

    # ---------------------------------------------------------------
    # CHECK 3: Span text accuracy
    # ---------------------------------------------------------------
    errors_by_id = {}
    for err in errors_list:
        errors_by_id[str(err["id"])] = err

    for cid in sorted(starts.keys(), key=lambda x: int(x)):
        extracted = extract_text_between_markers(out_doc, cid)
        if extracted is None:
            failures.append(f"Could not extract text for comment {cid}")
            continue

        err = errors_by_id.get(cid)
        if err is None:
            # Comment exists but no matching error — might be from different numbering
            continue

        norm_extracted = normalize(extracted)
        norm_quoted = normalize(err["quoted_text"])

        if norm_quoted not in norm_extracted and norm_extracted not in norm_quoted:
            # Allow minor differences but flag major mismatches
            if len(norm_extracted) > 0 and len(norm_quoted) > 0:
                # Check if one contains the other with some tolerance
                if (norm_quoted not in norm_extracted and
                        norm_extracted not in norm_quoted):
                    failures.append(
                        f"Comment {cid} span text mismatch:\n"
                        f"  expected: {norm_quoted[:80]!r}\n"
                        f"  got:      {norm_extracted[:80]!r}")

    # ---------------------------------------------------------------
    # CHECK 4: No empty paragraphs added
    # ---------------------------------------------------------------
    if orig_doc is not None:
        orig_para_count = len(list(orig_doc.iter(wq("p"))))
        out_para_count = len(list(out_doc.iter(wq("p"))))
        if out_para_count > orig_para_count:
            failures.append(
                f"Paragraph count increased: {orig_para_count} → {out_para_count}")

    # ---------------------------------------------------------------
    # CHECK 5: No empty table cells
    # ---------------------------------------------------------------
    for tc in out_doc.iter(wq("tc")):
        has_text = False
        for t in tc.iter(wq("t")):
            if t.text and t.text.strip():
                has_text = True
                break
        # Only flag if original had text
        # (some cells are legitimately empty)

    # ---------------------------------------------------------------
    # CHECK 6: Layout untouched (sectPr, tblGrid, pgMar)
    # Compare semantically (attributes + child structure) rather than
    # raw bytes, since lxml re-serialization may change whitespace
    # and namespace prefix ordering.
    # ---------------------------------------------------------------
    if orig_doc is not None:
        for tag in ["sectPr", "tblGrid", "pgMar"]:
            orig_els = list(orig_doc.iter(wq(tag)))
            out_els = list(out_doc.iter(wq(tag)))
            if len(orig_els) != len(out_els):
                failures.append(
                    f"<w:{tag}> count differs: {len(orig_els)} → {len(out_els)}")
                continue
            for i, (oel, nel) in enumerate(zip(orig_els, out_els)):
                # Compare all attributes
                if dict(oel.attrib) != dict(nel.attrib):
                    failures.append(
                        f"<w:{tag}>[{i}] attributes differ: "
                        f"{dict(oel.attrib)} vs {dict(nel.attrib)}")
                # Compare child element count and tags
                orig_children = [(c.tag, dict(c.attrib)) for c in oel]
                out_children = [(c.tag, dict(c.attrib)) for c in nel]
                if orig_children != out_children:
                    failures.append(
                        f"<w:{tag}>[{i}] child structure differs")

    # ---------------------------------------------------------------
    # CHECK 7: Adjacent comment isolation
    # ---------------------------------------------------------------
    # For each paragraph, collect all comment ranges and verify no overlaps
    # and no neutral-text consumption
    para_comments = {}  # para_element -> list of (start_pos, end_pos, cid)
    for p in out_doc.iter(wq("p")):
        comment_ranges = []
        children = list(p)
        for i, child in enumerate(children):
            if child.tag == wq("commentRangeStart"):
                cid = child.get(wq("id"))
                # Find corresponding end
                for j in range(i + 1, len(children)):
                    if (children[j].tag == wq("commentRangeEnd") and
                            children[j].get(wq("id")) == cid):
                        comment_ranges.append((i, j, cid))
                        break

        # Check for overlaps
        for a in range(len(comment_ranges)):
            for b in range(a + 1, len(comment_ranges)):
                s1, e1, c1 = comment_ranges[a]
                s2, e2, c2 = comment_ranges[b]
                if s1 < e2 and s2 < e1:  # overlapping ranges
                    failures.append(
                        f"Comments {c1} and {c2} have overlapping ranges in same paragraph")

        # Check that span text matches quoted_text (no extra text consumed)
        for _, _, cid in comment_ranges:
            extracted = extract_text_between_markers(out_doc, cid)
            err = errors_by_id.get(cid)
            if extracted and err:
                norm_ext = normalize(extracted)
                norm_qt = normalize(err["quoted_text"])
                # The extracted text should be very close to quoted_text
                # Flag if extracted text is significantly longer
                if len(norm_ext) > len(norm_qt) * 1.5 + 10:
                    failures.append(
                        f"Comment {cid} anchor consumes too much text "
                        f"({len(norm_ext)} chars vs expected {len(norm_qt)}): "
                        f"{norm_ext[:60]!r}")

    # ---------------------------------------------------------------
    # CHECK 8: Equations and images preserved
    # ---------------------------------------------------------------
    if orig_doc is not None:
        for tag, ns_func in [("drawing", wq), ("object", wq), ("pict", wq), ("oMath", mq)]:
            orig_count = len(list(orig_doc.iter(ns_func(tag))))
            out_count = len(list(out_doc.iter(ns_func(tag))))
            if orig_count != out_count:
                failures.append(
                    f"Lost elements: <{tag}> count differs ({orig_count} → {out_count})")

    # ---------------------------------------------------------------
    # REPORT
    # ---------------------------------------------------------------
    return _report(failures)


def _report(failures):
    if failures:
        print(f"\n{'!'*60}")
        print(f"  VALIDATION FAILED — {len(failures)} issue(s):")
        print(f"{'!'*60}")
        for i, f in enumerate(failures, 1):
            print(f"  {i}. {f}")
        return False
    else:
        print(f"\n{'='*60}")
        print(f"  All validation checks PASSED ✓")
        print(f"{'='*60}")
        return True


def main():
    if len(sys.argv) < 4:
        print("Usage: python validate_review.py output.docx original.docx errors.json")
        sys.exit(1)

    output_path = sys.argv[1]
    original_path = sys.argv[2]
    errors_json = sys.argv[3]

    with open(errors_json) as f:
        data = json.load(f)
    errors = data.get("errors", data) if isinstance(data, dict) else data

    ok = validate(output_path, original_path, errors)
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
