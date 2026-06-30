# DOCX Editorial Review Automation Tool

An automated two-stage pipeline that (1) sends research paper text to an NVIDIA NIM-hosted LLM for editorial review, then (2) programmatically inserts yellow highlights and Word comments into the original `.docx` at precise error locations — without corrupting formatting, margins, or document structure.

## Background

The previous manual approach (conversation `f1922e6a`) produced a reviewed DOCX with 36 comments, but had a confirmed bug: comment range boundaries could land mid-word because the highlighter walked text across `<w:r>` runs without splitting them at exact character offsets. This tool eliminates that class of bugs through a character-offset-mapped run-splitting algorithm.

---

## Proposed Changes

### Config & Dependencies

#### [NEW] [config.yaml](file:///home/satyam/Documents/peer_review/config.yaml)

```yaml
nvidia:
  api_key_env: "NVIDIA_API_KEY"
  base_url: "https://integrate.api.nvidia.com/v1"
  model: "meta/llama-3.3-70b-instruct"
  temperature: 0.2
  max_tokens: 8192

review:
  max_errors_per_paragraph: 5
  author_name: "Editorial Review"
  author_initials: "ER"

paths:
  input_docx: "RESEARCH PAPER- SHITAL-1 (1).docx"
  output_docx: "RESEARCH PAPER- SHITAL-1 (1) REVIEWED.docx"
  errors_json: "review_errors.json"
```

#### [NEW] [requirements.txt](file:///home/satyam/Documents/peer_review/requirements.txt)

Dependencies: `python-docx`, `lxml`, `openai`, `pydantic>=2.0`, `pyyaml`

---

### Stage 1: Error Detection

#### [NEW] [nvidia_review.py](file:///home/satyam/Documents/peer_review/nvidia_review.py)

**Text extraction** (using `python-docx`):
- Iterate `Document.paragraphs`, tag each with its index (`P0`, `P1`, …)
- Preserve paragraph boundaries; strip empty paragraphs but track their indices
- Output format: `"[P12] The signal processing technique was applied to ..."`

> [!IMPORTANT]
> **Known limitation — table text is excluded.** This tool processes only body paragraphs (`Document.paragraphs`). Text inside table cells is intentionally skipped in this version. Do NOT silently expand scope to include tables — that would introduce untested XML edit paths for `<w:tc>` elements. If table support is needed later, it will be designed and tested as a separate feature.

**LLM prompt design**:
- System prompt: strict academic editorial reviewer persona
- User prompt: the full indexed text, chunked if necessary (each chunk ≤ 6000 tokens to leave room for the response)
- Critical instruction embedded: *"`quoted_text` must be an exact, verbatim, contiguous substring copied character-for-character from the given paragraph. If you cannot quote exactly, shrink to a smaller unambiguous substring."*
- Response format: strict JSON, schema provided as example in prompt
- If the document exceeds one chunk, process in batches of ~30 paragraphs each, accumulating errors

**LLM response schema** (pydantic v2) — now includes disambiguation context:
```python
class ReviewError(BaseModel):
    id: int
    paragraph_index: int
    quoted_text: str           # min_length=3, the exact erroneous substring
    context_before: str = ""   # ~5-10 words immediately preceding quoted_text in the paragraph
    context_after: str = ""    # ~5-10 words immediately following quoted_text in the paragraph
    error_type: str
    issue: str
    correction: str

class ReviewResponse(BaseModel):
    errors: list[ReviewError]
```

> [!WARNING]
> **Disambiguation (feedback point #1):** The LLM must return `context_before` and `context_after` fields — a few words surrounding `quoted_text` — so that when `quoted_text` appears multiple times in the same paragraph (e.g. repeated "Signal" terminology errors), the correct instance can be identified by matching the surrounding context. The prompt must explicitly instruct the LLM to provide these fields. The matching algorithm uses them as follows:
> 1. Find ALL occurrences of `quoted_text` in the paragraph's flat text.
> 2. If exactly 1 match → use it.
> 3. If >1 match → for each match, extract the surrounding text from the paragraph and score overlap with `context_before`/`context_after` (word-level Jaccard or simple substring containment).
> 4. Pick the highest-scoring match. If scores are tied or all zero → skip and log for manual review. **Never silently pick the first occurrence.**

**Post-validation**:
1. Parse JSON — if fails, retry once with "return ONLY valid JSON, no markdown fences"
2. For each error, verify `quoted_text in paragraphs[paragraph_index].text` (exact substring)
3. If not found, try normalized comparison (collapse whitespace, normalize quotes/dashes/nbsp)
4. Drop and log any error that fails both checks
5. Save validated errors to `review_errors.json`

---

### Stage 2: DOCX Editing

#### [NEW] [apply_review.py](file:///home/satyam/Documents/peer_review/apply_review.py)

This is the critical module. It operates on raw XML using `lxml` — no `python-docx` for editing.

**Idempotency / re-run safety (feedback point #5):**

> [!CAUTION]
> Before any editing, `apply_review.py` must check:
> 1. If the input `.docx` already contains `word/comments.xml` or any `<w:commentRangeStart>` elements → **refuse to proceed** with a clear error: "Input file already contains comments. This tool must operate on the original unmodified .docx, not a previously-reviewed output."
> 2. Comment IDs start from 1 and are sequential. No collision check needed against pre-existing comments because we reject files that have them.
> 3. The output file path must differ from the input file path — never overwrite the original.

**High-level flow**:
1. Unzip the `.docx` to a temp directory
2. Pre-flight check: reject if comments already exist (see above)
3. Parse `word/document.xml` with lxml
4. Load the error JSON
5. For each paragraph, collect all errors targeting it
6. Apply the run-splitting + comment insertion algorithm (described below)
7. Create `word/comments.xml` with all comment bodies
8. Update `[Content_Types].xml` and `word/_rels/document.xml.rels` to register `comments.xml`
9. Repack the zip → output `.docx`

**The core algorithm — character-offset-mapped run splitting**:

**Convention: `start_char` is the inclusive index of the first character of the match. `end_char` is the exclusive index (one past the last character), following Python slice convention. So `flat_text[start_char:end_char] == quoted_text`. The char_map lookup uses `char_map[end_char - 1]` to get the inclusive last-character position in run coordinates.**

```
For each target paragraph element <w:p>:
  1. Collect all <w:r> children that contain <w:t> (text runs)
  2. Build flat_text = concatenation of all run texts
  3. Build char_map: for each character index i in flat_text,
     store char_map[i] = (run_index, offset_within_run)
     where offset_within_run is the 0-based position within that run's text
  
  4. For each error targeting this paragraph (sorted by descending start_char):
     a. Find ALL occurrences of quoted_text in flat_text
     b. If not found exactly, try normalized search (collapse whitespace,
        normalize curly→straight quotes, nbsp→space), mapping matches
        back to ORIGINAL character offsets
     c. If still not found → skip, log warning
     d. If exactly 1 match → use it
     e. If >1 match → disambiguate using context_before/context_after:
        - For each match at position m, extract flat_text[m-50:m] and
          flat_text[m+len:m+len+50]
        - Score each candidate by word overlap with context_before/context_after
        - Pick highest score; if tied → skip and log for manual review
     
     f. start_char = match position (inclusive)
        end_char = match position + len(quoted_text) (exclusive)
        
     g. Using char_map, determine:
        - start_run_idx, start_offset = char_map[start_char]
          (start_offset = 0-based position within start_run's text)
        - end_run_idx, end_offset = char_map[end_char - 1]
          (end_offset = 0-based position of the LAST matched character)
     
     h. SPLIT start_run at start_offset if start_offset > 0:
        - Create new_run_before: text = run_text[:start_offset], copy rPr
        - Modify start_run: text = run_text[start_offset:]
        - Insert new_run_before before start_run in the XML tree
     
     i. SPLIT end_run at (end_offset + 1) if (end_offset + 1) < len(end_run_text):
        - Create new_run_after: text = run_text[end_offset + 1:], copy rPr
        - Modify end_run: text = run_text[:end_offset + 1]
        - Insert new_run_after after end_run in the XML tree
        
        (end_offset is the last matched char's position within the run;
         end_offset + 1 is where the "after" portion starts;
         run_text[:end_offset + 1] keeps exactly the matched portion)
     
     j. Insert <w:commentRangeStart w:id="N"/> before the (possibly split) start_run
     k. Insert <w:commentRangeEnd w:id="N"/> after the (possibly split) end_run
     l. Insert comment reference run after commentRangeEnd:
        <w:r>
          <w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>
          <w:commentReference w:id="N"/>
        </w:r>
     
     m. Apply <w:highlight w:val="yellow"/> to rPr of ALL runs in
        [start_run .. end_run] range (after splitting)
```

> [!WARNING]
> **Critical: processing order is descending by start offset** within a paragraph, so run splits for later errors don't invalidate the char_map indices of earlier (higher-offset) errors. Two overlapping errors in the same paragraph are detected and both skipped with a log warning.

**Comment XML generation** (`word/comments.xml`):
- Three `<w:p>` blocks per comment: Error Type, Issue, Correction
- Author: `"Editorial Review"`, initials `"ER"` (matching the existing reviewed doc)
- Timestamp: current datetime in ISO format

**Content Types & Relationships updates**:
- Add `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>` to `[Content_Types].xml`
- Add `<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>` to `word/_rels/document.xml.rels`

---

### Stage 3: Validation

#### [NEW] [validate_review.py](file:///home/satyam/Documents/peer_review/validate_review.py)

Automated regression checklist — runs on the output `.docx`, fails loudly on any violation:

| Check | What it verifies |
|-------|-----------------|
| **Comment range integrity** | Every `commentRangeStart` has exactly one matching `commentRangeEnd` with the same `w:id` |
| **Comment reference exists** | Every `commentReference` id exists in `comments.xml` and vice versa |
| **Span text accuracy** | Re-extract text between each comment's rangeStart/rangeEnd; assert it equals (after normalization) the original `quoted_text` from the error JSON |
| **No empty paragraphs added** | Count of `<w:p>` elements hasn't increased vs original |
| **No empty table cells** | No table cell `<w:tc>` lost all its text |
| **Layout untouched** | `<w:sectPr>`, `<w:tblGrid>`, `<w:pgMar>` elements are byte-identical to original |
| **Adjacent comment isolation** | For every pair of comments whose ranges are in the same paragraph: assert ranges don't overlap, and no neutral (un-commented) text between them is consumed by either comment's anchor span |
| **Valid OOXML** | The file opens without repair warnings (basic structural check) |

> [!IMPORTANT]
> **Adjacent-comment overlap check (feedback point #3):** The previous bug wasn't a layout problem — it was a comment anchor consuming trailing text from the next sentence. The validator must explicitly test: for every two comments in the same paragraph, extract the actual text covered by each comment's `[rangeStart, rangeEnd]` span, and assert (a) the spans don't overlap, and (b) neither span includes text that isn't part of its `quoted_text` (after normalization). This catches the exact failure mode from the original bug.

Called automatically at the end of `apply_review.py`. If any check fails, the output file is not produced — the error is reported clearly.

---

### Documentation

#### [NEW] [README.md](file:///home/satyam/Documents/peer_review/README.md)

Usage guide:
```bash
# Stage 1: Generate error JSON from NVIDIA NIM
export NVIDIA_API_KEY="your-key-here"
python nvidia_review.py

# Stage 2: Apply review to DOCX
python apply_review.py

# Output: RESEARCH PAPER- SHITAL-1 (1) REVIEWED.docx
```

---

## Verification Plan

### Automated Tests

1. **Synthetic DOCX test** — Create a small `.docx` with:
   - A paragraph with bold mid-sentence (forces multi-run)
   - A paragraph with many RSID-split runs (simulating Word's spell-check fragmentation)
   - A paragraph with two errors close together (overlap/adjacency test)
   - A paragraph with the same phrase appearing twice (disambiguation test)
   - Run `apply_review.py` with a hand-crafted error JSON against this synthetic doc
   - Run `validate_review.py` on the output

2. **Run-splitting unit test with concrete numbers (feedback point #2):**

   > Test case: paragraph flat text = `"The quick brown fox jumps"` (25 chars)
   > Run boundaries: run0 = `"The quic"` (chars 0–7), run1 = `"k brown f"` (chars 8–16), run2 = `"ox jumps"` (chars 17–24)
   > `quoted_text` = `"brown fox"` → `start_char=10, end_char=19` (exclusive)
   > 
   > char_map[10] = (run1, offset=2) → "brown" starts at offset 2 within run1
   > char_map[18] = (run2, offset=1) → "x" is at offset 1 within run2
   > 
   > Split run1 at offset 2: new_run_before = `"k "`, run1 becomes `"brown f"`
   > Split run2 at offset 2: run2 becomes `"ox"`, new_run_after = `" jumps"`
   > 
   > Result: run0=`"The quic"`, new_before=`"k "`, run1=`"brown f"`, run2=`"ox"`, new_after=`" jumps"`
   > Highlighted/commented runs: run1 + run2 → `"brown fox"` ✓
   > Assert concatenation of all runs = original text ✓
   > Assert highlighted text = quoted_text ✓

3. **Duplicate-match disambiguation test** — Paragraph containing `"Signal"` twice, error targeting the second instance with `context_before="the band"`, `context_after="spectral density"`. Assert the comment anchors the second `"Signal"`, not the first.

4. **Full pipeline** — Run both stages on the actual research paper, then validate

### Manual Verification

- Open the output `.docx` in Word/LibreOffice and verify:
  - Comments appear in the review pane
  - Yellow highlights align with commented text
  - No formatting/layout damage
  - No repair warnings on open
