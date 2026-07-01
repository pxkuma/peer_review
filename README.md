# DocReview AI — Automated Editorial Review Pipeline

A two-stage pipeline that uses an NVIDIA NIM-hosted LLM to detect editorial
errors in `.docx` research papers, then programmatically inserts yellow
highlights and Word comments at exact error locations.

Deployable as a **Docker web app** (FastAPI + SSE streaming UI) or run
entirely from the command line.

---

## Quick Start (Web UI)

```bash
docker compose up --build
```

Then open **http://localhost:8000**, upload your `.docx`, paste your NVIDIA
API key, and click **Start Review**. Live pipeline logs stream in real time;
a download button appears when the reviewed document is ready.

---

## Quick Start (CLI)

```bash
pip install -r requirements.txt
export NVIDIA_API_KEY="nvapi-..."

# Stage 1 — detect errors
python nvidia_review.py --config config.yaml

# Stage 2 — inject highlights + comments
python apply_review.py --config config.yaml
```

---

## Pipeline Stages

### Stage 1 — Error Detection (`nvidia_review.py`)

1. Extracts body paragraph text from the input `.docx` (table text excluded by design)
2. Splits paragraphs into chunks (≈ 9 000 chars / ~3 000 tokens each) so the
   LLM gives **full attention to every section** of the document
3. Sends each chunk to the NVIDIA NIM chat completions API with strict
   instructions to review **every paragraph** in the chunk
4. Validates the LLM's JSON response with Pydantic
5. **Sanitizes context fields** — clears `context_before`/`context_after`
   whenever they duplicate or overlap with `quoted_text` (prevents
   false disambiguation failures)
6. **Deduplicates** errors with identical `quoted_text` in the same paragraph
   (keeps the first occurrence)
7. Verifies each `quoted_text` actually appears verbatim in its paragraph
8. Saves all verified errors to `errors_json` (default: `review_errors.json`)

**Output schema (`review_errors.json`):**

```json
{
  "metadata": { "model": "...", "total_errors": 17, "total_paragraphs": 631 },
  "errors": [
    {
      "id": 1,
      "paragraph_index": 166,
      "quoted_text": "exact erroneous substring",
      "context_before": "words immediately before",
      "context_after": "words immediately after",
      "error_type": "Terminology",
      "issue": "What is wrong.",
      "correction": "How to fix it."
    }
  ]
}
```

### Stage 2 — Apply Review (`apply_review.py`)

1. Refuses to process a `.docx` that already contains comments (idempotency guard)
2. Loads `review_errors.json`
3. For each error, locates `quoted_text` in the document XML using a
   character-offset map built from run text
4. **Sanitizes context at apply-time** (same overlap guard as Stage 1, applied
   both during pre-positioning and the re-search after each run split)
5. **Overlap policy:** when two errors in the same paragraph have overlapping
   text ranges, the **earlier error is kept** and only the later one is dropped
   (previously both were dropped — now coverage is maximised)
6. Splits runs at exact boundaries so highlights never bleed into adjacent text
7. Inserts `<w:commentRangeStart>`, `<w:commentRangeEnd>`,
   `<w:commentReference>` markers with stable, correctly-ordered comment IDs
8. Applies yellow `<w:highlight>` to matched runs only
9. Writes `word/comments.xml` with **Error Type / Issue / Correction** paragraphs
10. Runs the full 8-check validation suite automatically

**Output:** the reviewed `.docx` path specified in `config.yaml`.

### Stage 3 — Validation (`validate_review.py`)

Run standalone or called automatically by Stage 2:

```bash
python validate_review.py output.docx original.docx review_errors.json
```

**Checks performed:**

| # | Check |
|---|-------|
| 1 | `commentRangeStart` / `commentRangeEnd` pairing (each ID appears exactly once) |
| 2 | `commentReference` ↔ `comments.xml` cross-check |
| 3 | Span text matches `quoted_text` |
| 4 | Paragraph count not increased |
| 5 | Layout elements untouched (`sectPr`, `tblGrid`, `pgMar`) |
| 6 | Adjacent comments do not produce overlapping XML ranges |
| 7 | Comment anchor does not consume significantly more text than expected |
| 8 | Images, equations, and embedded objects preserved |

---

## Configuration (`config.yaml`)

```yaml
nvidia:
  api_key_env: "NVIDIA_API_KEY"
  base_url: "https://integrate.api.nvidia.com/v1"
  model: "meta/llama-3.3-70b-instruct"
  temperature: 0.2
  max_tokens: 8192

review:
  max_errors_per_paragraph: 5
  max_chars_per_chunk: 9000   # smaller = more thorough per-section LLM coverage
  author_name: "Editorial Review"
  author_initials: "ER"

paths:
  input_docx: "paper.docx"
  output_docx: "paper REVIEWED.docx"
  errors_json: "review_errors.json"
```

**Key tuning knobs:**

| Setting | Effect |
|---------|--------|
| `max_chars_per_chunk` | Smaller values = more API calls but better coverage of all sections. Default `9000` ≈ 3 000 tokens per call. |
| `max_errors_per_paragraph` | Hard cap sent to the LLM per paragraph. |
| `model` | Any NVIDIA NIM chat completions model. |

---

## Docker Deployment

```bash
# Build and start
docker compose up --build -d

# Tail logs
docker compose logs -f

# Stop
docker compose down
```

The `docker-compose.yml` bind-mounts the repo into `/app` so code edits are
reflected immediately without rebuilding. Job temp files are kept in a named
volume (`peer_review_jobs`) so they survive hot-reloads.

---

## Testing

```bash
python test_review.py
```

Runs a run-splitting unit test and a full synthetic DOCX pipeline test
(creates a temporary `.docx`, applies a mock error, validates output).

---

## File Structure

| File | Purpose |
|------|---------|
| `nvidia_review.py` | Stage 1: LLM-based error detection + context sanitization |
| `apply_review.py` | Stage 2: DOCX editing — highlights, comments, run splitting |
| `validate_review.py` | Stage 3: 8-check regression validation suite |
| `server.py` | FastAPI web server — upload, SSE log streaming, download |
| `frontend.html` | Single-file web UI (dark theme, drag-and-drop, terminal log view) |
| `test_review.py` | Unit tests + synthetic pipeline test |
| `config.yaml` | Configuration (model, paths, chunk size, author) |
| `review_errors.json` | Stage 1 output / Stage 2 input |
| `Dockerfile` | Container image definition |
| `docker-compose.yml` | Compose service + named volume |

---

## Known Limitations

- **Table text is excluded.** Only body paragraphs are reviewed. Adding table
  cell support requires a separate design and test cycle.
- **Idempotency:** `apply_review.py` refuses to process a `.docx` that already
  contains comments. Always run it against the original, unmodified file.
- **Non-text runs skipped.** Runs containing images, equations (`oMath`),
  or embedded objects are never split or modified.
- **Context disambiguation:** if the same `quoted_text` appears more than once
  in a paragraph and context fields are insufficient to disambiguate, the error
  is skipped and logged rather than anchored to the wrong location.
