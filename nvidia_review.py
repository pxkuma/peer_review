#!/usr/bin/env python3
"""
Stage 1: NVIDIA NIM Editorial Review

Extracts text from a .docx research paper, sends it to an NVIDIA NIM-hosted LLM
for editorial review, validates the JSON response, and saves verified errors to disk.

Usage:
    export NVIDIA_API_KEY="your-key"
    python nvidia_review.py [--config config.yaml]
"""

import argparse
import asyncio
import json
import logging
import os
import re
import sys
import unicodedata
from pathlib import Path
from typing import Optional

import httpx
import yaml
from docx import Document
from openai import OpenAI
from pydantic import BaseModel, Field, field_validator

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Pydantic models
# ---------------------------------------------------------------------------

class ReviewError(BaseModel):
    """A single editorial error detected by the LLM."""
    id: int
    paragraph_index: int
    quoted_text: str = Field(min_length=3)
    context_before: str = ""
    context_after: str = ""
    error_type: str
    issue: str
    correction: str

    @field_validator("quoted_text")
    @classmethod
    def no_ellipsis(cls, v: str) -> str:
        if "..." in v or "…" in v:
            raise ValueError("quoted_text must not contain ellipses — quote exactly")
        return v


class ReviewResponse(BaseModel):
    """Top-level response from the LLM."""
    errors: list[ReviewError]


# ---------------------------------------------------------------------------
# Text extraction
# ---------------------------------------------------------------------------

def extract_paragraphs(docx_path: str) -> dict[int, str]:
    """
    Extract body paragraphs from a .docx file.

    Returns a dict mapping paragraph_index → paragraph text.
    Empty paragraphs are tracked (key exists, value is "") so indices stay stable.

    NOTE: Table cell text is intentionally excluded in this version.
    This is a known limitation — do not add table support without a separate
    design + test cycle.
    """
    doc = Document(docx_path)
    paragraphs: dict[int, str] = {}
    for i, para in enumerate(doc.paragraphs):
        paragraphs[i] = para.text
    log.info("Extracted %d paragraphs (%d non-empty)",
             len(paragraphs),
             sum(1 for t in paragraphs.values() if t.strip()))
    return paragraphs


def build_prompt_chunks(paragraphs: dict[int, str],
                        max_chars_per_chunk: int = 9000) -> list[str]:
    """
    Build prompt text chunks from indexed paragraphs.

    Each chunk is a block of "[P<idx>] <text>" lines, sized to stay under
    ~3000 tokens (approx max_chars_per_chunk characters). Smaller chunks
    ensure the LLM gives full attention to every section of the document.
    """
    chunks: list[str] = []
    current_lines: list[str] = []
    current_len = 0

    for idx in sorted(paragraphs.keys()):
        text = paragraphs[idx].strip()
        if not text:
            continue
        line = f"[P{idx}] {text}"
        line_len = len(line) + 1  # +1 for newline
        if current_len + line_len > max_chars_per_chunk and current_lines:
            chunks.append("\n".join(current_lines))
            current_lines = []
            current_len = 0
        current_lines.append(line)
        current_len += line_len

    if current_lines:
        chunks.append("\n".join(current_lines))

    log.info("Split into %d prompt chunk(s)", len(chunks))
    return chunks


# ---------------------------------------------------------------------------
# Normalization helpers (for post-validation)
# ---------------------------------------------------------------------------

def normalize_text(text: str) -> str:
    """Normalize whitespace, quotes, dashes for comparison."""
    # Normalize unicode
    text = unicodedata.normalize("NFC", text)
    # Curly quotes → straight
    text = text.replace("\u2018", "'").replace("\u2019", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    # Non-breaking space → regular space
    text = text.replace("\u00a0", " ")
    # En-dash / em-dash → hyphen
    text = text.replace("\u2013", "-").replace("\u2014", "-")
    # Collapse whitespace
    text = re.sub(r"\s+", " ", text).strip()
    return text


# ---------------------------------------------------------------------------
# LLM interaction
# ---------------------------------------------------------------------------

SYSTEM_PROMPT = """\
You are a senior peer reviewer and copy editor for an academic journal.
You will receive excerpts from a research paper, one paragraph per line,
prefixed with a paragraph index like [P12].

Your task: identify editorial errors in the text and return them as strict JSON.

CRITICAL RULES:
1. Return ONLY valid JSON — no markdown fences, no commentary, no text outside the JSON.
2. Use this exact schema:
{
  "errors": [
    {
      "id": <sequential integer starting from START_ID>,
      "paragraph_index": <the integer from the [P<n>] prefix>,
      "quoted_text": "<EXACT verbatim contiguous substring from that paragraph that is wrong — copy-paste character-for-character, no paraphrasing, no ellipses, no reformatting>",
      "context_before": "<approximately 5-10 words that immediately PRECEDE quoted_text in the paragraph — must NOT repeat or overlap with quoted_text>",
      "context_after": "<approximately 5-10 words that immediately FOLLOW quoted_text in the paragraph — must NOT repeat or overlap with quoted_text>",
      "error_type": "<category: Terminology, Grammar, Structural Duplication, Unsupported Claim, Citation Error, Numbering Error, etc.>",
      "issue": "<one sentence describing what is wrong>",
      "correction": "<one sentence describing the fix>"
    }
  ]
}

3. quoted_text MUST be an exact, verbatim, contiguous substring copied
   character-for-character from the given paragraph. If you cannot quote it
   exactly, SHRINK quoted_text to a smaller unambiguous substring rather than
   approximate it. Never paraphrase. Never add ellipses. Never change quotation
   marks or dashes.

4. context_before MUST be the words immediately BEFORE quoted_text — they must
   NOT appear inside quoted_text. context_after MUST be the words immediately
   AFTER quoted_text — they must NOT appear inside quoted_text. These are used
   to precisely locate quoted_text when it appears more than once.
   If quoted_text is at the very start of the paragraph, context_before is "".
   If at the very end, context_after is "".

5. REVIEW EVERY PARAGRAPH THOROUGHLY. Do not skip any section. Every paragraph
   in the input must be examined for errors even if only some have issues.

6. Focus on: terminology errors, word substitution artifacts, grammar issues,
   structural duplications, unsupported claims, citation format errors,
   incorrect section numbering, and any other clear editorial problems.

7. Do NOT flag stylistic preferences or matters of opinion. Only flag clear errors.

8. Limit to at most MAX_ERRORS errors per paragraph.
"""

USER_PROMPT_TEMPLATE = """\
Review ALL of the following paragraphs for editorial errors.
Examine each paragraph carefully — do not skip any.
Return strict JSON only, following the schema from your instructions.
Start error IDs from {start_id}.

---
{text}
---
"""


async def call_nvidia_nim_async(client: OpenAI,
                               model: str,
                               text_chunk: str,
                               start_id: int,
                               max_errors_per_para: int,
                               temperature: float,
                               max_tokens: int,
                               timeout_seconds: float = 90.0) -> Optional[str]:
    """
    Async wrapper: calls the NVIDIA NIM API with a hard per-call timeout.

    Uses streaming so the first token arrives quickly (improves perceived
    latency) and accumulates the full response for JSON parsing.
    Falls back to non-streaming on timeout/error.
    """
    system = SYSTEM_PROMPT.replace("MAX_ERRORS", str(max_errors_per_para)).replace(
        "START_ID", str(start_id))
    user = USER_PROMPT_TEMPLATE.format(start_id=start_id, text=text_chunk)

    log.info("Calling NIM API (model=%s, start_id=%d, chunk_len=%d chars)",
             model, start_id, len(text_chunk))

    loop = asyncio.get_event_loop()

    def _do_call() -> Optional[str]:
        """Synchronous blocking call — run in thread executor."""
        try:
            # Use streaming to reduce time-to-first-token
            collected: list[str] = []
            with client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": system},
                    {"role": "user", "content": user},
                ],
                temperature=temperature,
                max_tokens=max_tokens,
                stream=True,
            ) as stream:
                for chunk in stream:
                    delta = chunk.choices[0].delta.content
                    if delta:
                        collected.append(delta)
            content = "".join(collected)
            log.info("Received streamed response (%d chars)", len(content))
            return content
        except Exception as e:
            log.error("NIM API call failed: %s", e)
            return None

    try:
        # Run in thread executor with an asyncio timeout
        result = await asyncio.wait_for(
            loop.run_in_executor(None, _do_call),
            timeout=timeout_seconds,
        )
        return result
    except asyncio.TimeoutError:
        log.error("NIM API call timed out after %.0fs (start_id=%d)",
                  timeout_seconds, start_id)
        return None


def parse_llm_response(raw: str, client: OpenAI, model: str,
                       temperature: float, max_tokens: int) -> Optional[ReviewResponse]:
    """
    Parse the LLM's JSON response.

    Strategy (cheapest-first to avoid unnecessary API calls):
      1. Strip markdown fences and try direct json.loads()
      2. Regex-extract the outermost {...} blob and try again
      3. Only if both fail: fire a second LLM call to fix the JSON
    """
    def _try_parse(text: str) -> Optional[ReviewResponse]:
        text = text.strip()
        # Strip markdown fences
        if text.startswith("```"):
            text = re.sub(r"^```[a-z]*\s*\n?", "", text)
            text = re.sub(r"\n?```\s*$", "", text)
        try:
            data = json.loads(text)
            return ReviewResponse.model_validate(data)
        except Exception:
            return None

    # Attempt 1: direct parse
    result = _try_parse(raw)
    if result is not None:
        return result

    log.warning("Direct JSON parse failed — trying regex extraction before LLM retry")

    # Attempt 2: regex-extract outermost JSON object (cheap, no API call)
    m = re.search(r'(\{.*\})', raw, re.DOTALL)
    if m:
        result = _try_parse(m.group(1))
        if result is not None:
            log.info("JSON recovered via regex extraction")
            return result

    log.warning("Regex extraction failed — falling back to LLM repair call")

    # Attempt 3: ask LLM to repair the JSON (last resort — costs a full API call)
    try:
        retry_response = client.chat.completions.create(
            model=model,
            messages=[
                {"role": "system", "content": "You previously returned invalid JSON. "
                 "Return ONLY the corrected valid JSON, no markdown fences, no commentary."},
                {"role": "user", "content": f"Fix this JSON:\n{raw}"},
            ],
            temperature=0.0,          # deterministic repair
            max_tokens=max_tokens,
        )
        retry_content = retry_response.choices[0].message.content or ""
        result = _try_parse(retry_content)
        if result is not None:
            return result
        log.error("LLM repair call also produced invalid JSON")
        return None
    except Exception as e:
        log.error("LLM repair call failed: %s", e)
        return None


def sanitize_context(error: ReviewError, para_text: str) -> ReviewError:
    """
    Ensure context_before and context_after do not overlap with quoted_text.
    If the context equals or contains the quoted_text, clear it so the
    disambiguator doesn't get confused.
    """
    qt = error.quoted_text
    norm_qt = normalize_text(qt)

    cb = error.context_before
    ca = error.context_after

    # Clear context_before if it overlaps with quoted_text
    norm_cb = normalize_text(cb)
    if norm_cb and (norm_cb in norm_qt or norm_qt in norm_cb or cb.strip() == qt.strip()):
        log.warning("Error %d: context_before overlaps with quoted_text — clearing",
                    error.id)
        error = error.model_copy(update={"context_before": ""})

    # Clear context_after if it overlaps with quoted_text
    norm_ca = normalize_text(ca)
    if norm_ca and (norm_ca in norm_qt or norm_qt in norm_ca or ca.strip() == qt.strip()):
        log.warning("Error %d: context_after overlaps with quoted_text — clearing",
                    error.id)
        error = error.model_copy(update={"context_after": ""})

    return error


def verify_errors(errors: list[ReviewError],
                  paragraphs: dict[int, str]) -> list[ReviewError]:
    """
    Verify each error's quoted_text actually appears in its paragraph.

    Tries exact match first, then normalized match. Drops and logs errors
    that fail both checks.

    Also sanitizes context fields to prevent disambiguation failures,
    and removes duplicate quoted_text within the same paragraph (keeps first).
    """
    verified: list[ReviewError] = []
    dropped = 0
    seen: dict[tuple, bool] = {}  # (paragraph_index, normalized_quoted_text) -> True

    for err in errors:
        para_text = paragraphs.get(err.paragraph_index)
        if para_text is None:
            log.warning("DROPPED error %d: paragraph_index %d does not exist",
                        err.id, err.paragraph_index)
            dropped += 1
            continue

        # Exact match
        found = False
        if err.quoted_text in para_text:
            found = True

        # Normalized match
        if not found:
            norm_para = normalize_text(para_text)
            norm_quoted = normalize_text(err.quoted_text)
            if norm_quoted in norm_para:
                log.info("Error %d: quoted_text matched after normalization (para %d)",
                         err.id, err.paragraph_index)
                found = True

        if not found:
            log.warning(
                "DROPPED error %d (para %d): quoted_text not found in paragraph. "
                "quoted_text=%r",
                err.id, err.paragraph_index, err.quoted_text[:80])
            dropped += 1
            continue

        # Dedup: skip if same (para, quoted_text) already seen
        norm_key = (err.paragraph_index, normalize_text(err.quoted_text))
        if norm_key in seen:
            log.warning("DROPPED error %d (para %d): duplicate quoted_text %r — keeping first",
                        err.id, err.paragraph_index, err.quoted_text[:60])
            dropped += 1
            continue
        seen[norm_key] = True

        # Sanitize context fields
        err = sanitize_context(err, para_text)

        verified.append(err)

    log.info("Verified %d errors, dropped %d", len(verified), dropped)
    return verified


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

async def _process_chunk(sem: asyncio.Semaphore,
                         chunk_index: int,
                         total_chunks: int,
                         chunk: str,
                         start_id: int,
                         client: OpenAI,
                         nvidia_cfg: dict,
                         review_cfg: dict) -> list[ReviewError]:
    """
    Process a single prompt chunk under the concurrency semaphore.
    Returns a (possibly empty) list of verified errors for this chunk.
    """
    async with sem:
        log.info("Processing chunk %d/%d (start_id=%d)", chunk_index + 1, total_chunks, start_id)
        raw = await call_nvidia_nim_async(
            client=client,
            model=nvidia_cfg["model"],
            text_chunk=chunk,
            start_id=start_id,
            max_errors_per_para=review_cfg["max_errors_per_paragraph"],
            temperature=nvidia_cfg["temperature"],
            max_tokens=nvidia_cfg["max_tokens"],
            timeout_seconds=review_cfg.get("timeout_seconds", 90),
        )

    if raw is None:
        log.error("Chunk %d: API call returned None, skipping", chunk_index + 1)
        return []

    parsed = parse_llm_response(
        raw, client, nvidia_cfg["model"],
        nvidia_cfg["temperature"], nvidia_cfg["max_tokens"])

    if parsed is None:
        log.error("Chunk %d: could not parse response, skipping", chunk_index + 1)
        return []

    log.info("Chunk %d: parsed %d errors", chunk_index + 1, len(parsed.errors))
    return parsed.errors


async def async_main():
    parser = argparse.ArgumentParser(description="Stage 1: NVIDIA NIM Editorial Review")
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml")
    args = parser.parse_args()

    # Load config
    config_path = Path(args.config)
    if not config_path.exists():
        log.error("Config file not found: %s", config_path)
        sys.exit(1)
    with open(config_path) as f:
        cfg = yaml.safe_load(f)

    nvidia_cfg = cfg["nvidia"]
    review_cfg = cfg["review"]
    paths_cfg = cfg["paths"]

    # Resolve paths relative to config file location
    base_dir = config_path.parent
    input_docx = base_dir / paths_cfg["input_docx"]
    errors_json = base_dir / paths_cfg["errors_json"]

    if not input_docx.exists():
        log.error("Input DOCX not found: %s", input_docx)
        sys.exit(1)

    # Get API key
    api_key = os.environ.get(nvidia_cfg["api_key_env"])
    if not api_key:
        log.error("Environment variable %s not set", nvidia_cfg["api_key_env"])
        sys.exit(1)

    # Initialize client
    client = OpenAI(
        api_key=api_key,
        base_url=nvidia_cfg["base_url"],
        timeout=httpx.Timeout(
            connect=10.0,
            read=review_cfg.get("timeout_seconds", 90),
            write=10.0,
            pool=5.0,
        ),
    )

    # Extract text
    paragraphs = extract_paragraphs(str(input_docx))

    # Build prompt chunks (smaller chunks = better LLM attention per section)
    max_chars = review_cfg.get("max_chars_per_chunk", 4500)
    chunks = build_prompt_chunks(paragraphs, max_chars_per_chunk=max_chars)

    # Assign stable start_ids per chunk BEFORE concurrent dispatch
    # Each chunk gets a non-overlapping ID range (max 5 errors/para × chunk paragraphs,
    # but we over-provision with a fixed stride of 500 to be safe).
    ID_STRIDE = 500
    chunk_start_ids = [1 + i * ID_STRIDE for i in range(len(chunks))]

    # Concurrency semaphore — honour config knob
    max_concurrency = review_cfg.get("max_concurrent_chunks", 4)
    sem = asyncio.Semaphore(max_concurrency)
    log.info("Dispatching %d chunks with max_concurrency=%d", len(chunks), max_concurrency)

    # Fire all chunks concurrently (up to semaphore limit)
    tasks = [
        _process_chunk(
            sem=sem,
            chunk_index=i,
            total_chunks=len(chunks),
            chunk=chunk,
            start_id=chunk_start_ids[i],
            client=client,
            nvidia_cfg=nvidia_cfg,
            review_cfg=review_cfg,
        )
        for i, chunk in enumerate(chunks)
    ]
    results: list[list[ReviewError]] = await asyncio.gather(*tasks)

    # Flatten results (preserve chunk order)
    all_errors: list[ReviewError] = [err for chunk_errs in results for err in chunk_errs]

    # Verify all errors against paragraph text
    verified = verify_errors(all_errors, paragraphs)

    # Re-number IDs sequentially (1-based, stable)
    for i, err in enumerate(verified, start=1):
        err.id = i

    # Save to JSON
    output = {
        "metadata": {
            "input_docx": str(input_docx),
            "model": nvidia_cfg["model"],
            "total_errors": len(verified),
            "total_paragraphs": len(paragraphs),
        },
        "errors": [err.model_dump() for err in verified],
    }

    with open(errors_json, "w", encoding="utf-8") as f:
        json.dump(output, f, indent=2, ensure_ascii=False)

    log.info("Saved %d verified errors to %s", len(verified), errors_json)

    # Print summary
    print(f"\n{'='*60}")
    print(f"  Stage 1 Complete: {len(verified)} errors detected")
    print(f"  Output: {errors_json}")
    print(f"{'='*60}")

    for err in verified:
        print(f"\n  [{err.id}] P{err.paragraph_index} | {err.error_type}")
        print(f"       quoted: {err.quoted_text[:70]}{'...' if len(err.quoted_text)>70 else ''}")
        print(f"       issue:  {err.issue[:70]}{'...' if len(err.issue)>70 else ''}")


def main():
    asyncio.run(async_main())


if __name__ == "__main__":
    main()
