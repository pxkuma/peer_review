# DOCX Editorial Review Automation Tool

A two-stage pipeline that uses an NVIDIA NIM-hosted LLM to detect editorial errors in `.docx` research papers, then programmatically inserts yellow highlights and Word comments at exact error locations.

## Prerequisites

```bash
pip install -r requirements.txt
export NVIDIA_API_KEY="your-nvidia-nim-api-key"
```

## Usage

### Stage 1: Error Detection

```bash
python nvidia_review.py [--config config.yaml]
```

**What it does:**
1. Extracts body paragraph text from the input `.docx` (table text is excluded by design)
2. Sends indexed paragraphs to the NVIDIA NIM chat completions API
3. Validates the LLM's JSON response with pydantic
4. Verifies each `quoted_text` actually appears in its referenced paragraph
5. Saves validated errors to `review_errors.json`

**Output:** `review_errors.json` — a list of error objects, each with:
- `paragraph_index`: which paragraph contains the error
- `quoted_text`: the exact erroneous substring
- `context_before` / `context_after`: surrounding words for disambiguation
- `error_type`, `issue`, `correction`: the editorial feedback

### Stage 2: Apply Review to DOCX

```bash
python apply_review.py [--config config.yaml]
```

**What it does:**
1. Opens the original `.docx` (refuses to process already-reviewed files)
2. Loads `review_errors.json`
3. For each error, locates `quoted_text` in the document XML using a character-offset map
4. Splits runs at exact boundaries to avoid anchoring comments to wrong text
5. Inserts `<w:commentRangeStart>`, `<w:commentRangeEnd>`, `<w:commentReference>` markers
6. Applies yellow highlights to the matched runs only
7. Creates `word/comments.xml` with Error Type / Issue / Correction paragraphs
8. Runs the full validation suite automatically

**Output:** The reviewed `.docx` specified in `config.yaml` (default: `RESEARCH PAPER- SHITAL-1 (1) REVIEWED.docx`)

### Standalone Validation

```bash
python validate_review.py output.docx original.docx review_errors.json
```

### Testing

```bash
python test_review.py
```

Runs a concrete run-splitting unit test and a full synthetic DOCX pipeline test.

## Configuration

Edit `config.yaml` to change:
- **Model**: `nvidia.model` — any NIM-hosted chat model
- **File paths**: `paths.input_docx`, `paths.output_docx`, `paths.errors_json`
- **Review settings**: `review.max_errors_per_paragraph`, `review.author_name`

## Known Limitations

- **Table text is excluded.** Only body paragraphs are processed. Adding table cell support requires separate design and testing.
- **Idempotency:** `apply_review.py` refuses to process a `.docx` that already contains comments. Always run it against the original unmodified file.
- **Overlapping errors:** If two errors in the same paragraph have overlapping text ranges, both are skipped and logged rather than producing broken XML.

## File Structure

| File | Purpose |
|------|---------|
| `nvidia_review.py` | Stage 1: LLM-based error detection |
| `apply_review.py` | Stage 2: DOCX editing (highlights + comments) |
| `validate_review.py` | Regression validation suite (7 checks) |
| `test_review.py` | Unit tests + synthetic DOCX pipeline test |
| `config.yaml` | Configuration (model, paths, settings) |
| `review_errors.json` | Stage 1 output / Stage 2 input |
