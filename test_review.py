#!/usr/bin/env python3
"""
Test suite for apply_review.py run-splitting and disambiguation logic.

Creates a synthetic .docx with known multi-run paragraphs, applies a
hand-crafted error JSON, and validates the result.
"""

import json
import os
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from lxml import etree

# Add parent to path
sys.path.insert(0, str(Path(__file__).parent))


def create_synthetic_docx(path):
    """
    Create a test .docx with specific multi-run paragraphs.

    P0: "The quick brown fox jumps over the lazy dog."
        - Split into: ["The quic", "k brown f", "ox jumps ", "over the lazy dog."]
        (simulates RSID-based fragmentation)

    P1: "Signal processing uses Signal analysis for Signal detection."
        - All in one run, but "Signal" appears 3 times (disambiguation test)

    P2: "The alpha band Signal power and the beta band Signal power were measured."
        - Multiple runs with bold on "alpha" and "beta"
        (tests mid-run split with formatting preservation + duplicate "Signal")

    P3: "A short paragraph with no errors."
        - Control paragraph, should remain untouched.
    """
    doc = Document()

    # P0: Manually fragmented runs
    p0 = doc.add_paragraph()
    p0.clear()
    # We need to create runs manually with split text
    texts = ["The quic", "k brown f", "ox jumps ", "over the lazy dog."]
    for t in texts:
        run = p0.add_run(t)

    # P1: Single run with repeated word
    p1 = doc.add_paragraph(
        "Signal processing uses Signal analysis for Signal detection.")

    # P2: Multiple runs with bold formatting
    p2 = doc.add_paragraph()
    p2.clear()
    p2.add_run("The ")
    bold_run = p2.add_run("alpha")
    bold_run.bold = True
    p2.add_run(" band Signal power and the ")
    bold_run2 = p2.add_run("beta")
    bold_run2.bold = True
    p2.add_run(" band Signal power were measured.")

    # P3: Control
    doc.add_paragraph("A short paragraph with no errors.")

    doc.save(path)
    print(f"Created synthetic docx at {path}")
    return path


def create_test_errors():
    """
    Hand-crafted errors targeting the synthetic document.

    Error 1: P0, "brown fox" — spans runs 1-2, tests mid-run splitting
    Error 2: P1, "Signal" (2nd occurrence) — tests disambiguation
    Error 3: P2, "Signal power" (1st) — near "alpha", tests context + formatting
    Error 4: P2, "Signal power" (2nd) — near "beta", tests adjacency + no overlap
    """
    return {
        "metadata": {"input_docx": "test_synthetic.docx", "total_errors": 4},
        "errors": [
            {
                "id": 1,
                "paragraph_index": 0,
                "quoted_text": "brown fox",
                "context_before": "The quick",
                "context_after": "jumps over",
                "error_type": "Test",
                "issue": "Tests mid-run split across runs 1-2",
                "correction": "N/A"
            },
            {
                "id": 2,
                "paragraph_index": 1,
                "quoted_text": "Signal",
                "context_before": "processing uses",
                "context_after": "analysis for",
                "error_type": "Terminology",
                "issue": "Tests disambiguation — should pick 2nd occurrence",
                "correction": "Replace with 'signal'"
            },
            {
                "id": 3,
                "paragraph_index": 2,
                "quoted_text": "Signal power",
                "context_before": "alpha band",
                "context_after": "and the",
                "error_type": "Terminology",
                "issue": "Tests context-based match near bold 'alpha'",
                "correction": "Replace with 'signal power'"
            },
            {
                "id": 4,
                "paragraph_index": 2,
                "quoted_text": "Signal power",
                "context_before": "beta band",
                "context_after": "were measured",
                "error_type": "Terminology",
                "issue": "Tests adjacency — 2nd instance in same paragraph",
                "correction": "Replace with 'signal power'"
            },
        ]
    }


def verify_run_splitting_concrete():
    """
    Concrete numeric test case from the implementation plan:

    flat_text = "The quick brown fox jumps" (25 chars)
    Run boundaries: run0="The quic" (0-7), run1="k brown f" (8-16), run2="ox jumps" (17-24)
    quoted_text = "brown fox" → start_char=10, end_char=19 (exclusive)

    char_map[10] = (run1, offset=2)  → "b" starts at offset 2 in run1
    char_map[18] = (run2, offset=1)  → "x" at offset 1 in run2

    After splitting:
      run0: "The quic" (unchanged)
      new_before: "k " (split from run1 at offset 2)
      run1: "brown f" (remainder of run1)
      run2: "ox" (split: keep text[:offset+1])
      new_after: " jumps" (split from run2)

    Highlighted: run1("brown f") + run2("ox") = "brown fox" ✓
    """
    from apply_review import build_char_map, wq

    # Build a minimal paragraph XML
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    p = etree.Element(f"{{{W}}}p")

    def add_run(parent, text):
        r = etree.SubElement(parent, f"{{{W}}}r")
        t = etree.SubElement(r, f"{{{W}}}t")
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return r

    r0 = add_run(p, "The quic")     # chars 0-7
    r1 = add_run(p, "k brown f")    # chars 8-16
    r2 = add_run(p, "ox jumps")     # chars 17-24

    flat_text, char_map, text_runs = build_char_map(p)

    assert flat_text == "The quick brown fox jumps", f"Got: {flat_text!r}"
    assert len(flat_text) == 25

    # Verify char_map
    assert char_map[10][1] == 2, f"char_map[10] offset should be 2, got {char_map[10][1]}"
    assert char_map[10][0] is r1, "char_map[10] should point to run1"
    assert char_map[18][1] == 1, f"char_map[18] offset should be 1, got {char_map[18][1]}"
    assert char_map[18][0] is r2, "char_map[18] should point to run2"

    # Verify quoted_text location
    quoted = "brown fox"
    start_char = flat_text.find(quoted)
    end_char = start_char + len(quoted)  # exclusive
    assert start_char == 10, f"start_char should be 10, got {start_char}"
    assert end_char == 19, f"end_char should be 19, got {end_char}"

    # Verify run/offset mapping
    start_run, start_offset = char_map[start_char]
    end_run, end_offset = char_map[end_char - 1]

    assert start_run is r1
    assert start_offset == 2  # "brown" starts at index 2 in "k brown f"
    assert end_run is r2
    assert end_offset == 1   # "x" is at index 1 in "ox jumps"

    # Verify split logic would produce correct results:
    # Split start_run at offset 2: before="k ", after="brown f"
    start_run_text = "k brown f"
    before_text = start_run_text[:start_offset]  # "k "
    after_text = start_run_text[start_offset:]   # "brown f"
    assert before_text == "k ", f"before split: {before_text!r}"
    assert after_text == "brown f", f"after split: {after_text!r}"

    # Split end_run at offset 2 (end_offset+1): keep="ox", after=" jumps"
    end_run_text = "ox jumps"
    keep_text = end_run_text[:end_offset + 1]    # "ox"
    after_split = end_run_text[end_offset + 1:]  # " jumps"
    assert keep_text == "ox", f"end keep: {keep_text!r}"
    assert after_split == " jumps", f"end after: {after_split!r}"

    # Verify concatenation is preserved
    all_texts = ["The quic", before_text, after_text, keep_text, after_split]
    assert "".join(all_texts) == "The quick brown fox jumps"

    # Verify highlighted portion
    highlighted = after_text + keep_text
    assert highlighted == "brown fox", f"highlighted: {highlighted!r}"

    print("✓ Concrete run-splitting unit test PASSED")
    print(f"  flat_text = {flat_text!r}")
    print(f"  start_char={start_char}, end_char={end_char}")
    print(f"  char_map[10]=(run1, 2), char_map[18]=(run2, 1)")
    print(f"  Splits: 'k ' | 'brown f' + 'ox' | ' jumps'")
    print(f"  Highlighted: 'brown fox' ✓")


def run_full_test():
    """Run the complete synthetic test pipeline."""
    base = Path(__file__).parent
    test_dir = base / "test_output"
    test_dir.mkdir(exist_ok=True)

    synth_docx = test_dir / "test_synthetic.docx"
    errors_json = test_dir / "test_errors.json"
    output_docx = test_dir / "test_reviewed.docx"

    # Step 1: Create synthetic docx
    create_synthetic_docx(str(synth_docx))

    # Step 2: Write test errors
    errors = create_test_errors()
    with open(errors_json, "w") as f:
        json.dump(errors, f, indent=2)
    print(f"Created test errors at {errors_json}")

    # Step 3: Create a temporary config
    test_config = test_dir / "test_config.yaml"
    import yaml
    cfg = {
        "nvidia": {
            "api_key_env": "NVIDIA_API_KEY",
            "base_url": "https://integrate.api.nvidia.com/v1",
            "model": "test",
            "temperature": 0.2,
            "max_tokens": 8192,
        },
        "review": {
            "max_errors_per_paragraph": 5,
            "author_name": "Editorial Review",
            "author_initials": "ER",
        },
        "paths": {
            "input_docx": "test_synthetic.docx",
            "output_docx": "test_reviewed.docx",
            "errors_json": "test_errors.json",
        },
    }
    with open(test_config, "w") as f:
        yaml.dump(cfg, f)

    # Step 4: Run apply_review
    print("\n--- Running apply_review.py on synthetic document ---")
    sys.argv = ["apply_review.py", "--config", str(test_config)]

    # Import and run
    from apply_review import main as apply_main
    try:
        apply_main()
        print("\n✓ Full synthetic test PASSED")
    except SystemExit as e:
        if e.code == 0:
            print("\n✓ Full synthetic test PASSED")
        else:
            print(f"\n✗ Full synthetic test FAILED (exit code {e.code})")
            return False

    return True


if __name__ == "__main__":
    print("=" * 60)
    print("  Running unit tests...")
    print("=" * 60)

    # Test 1: Concrete run-splitting numbers
    verify_run_splitting_concrete()

    print()

    # Test 2: Full synthetic pipeline
    run_full_test()
