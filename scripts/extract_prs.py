#!/usr/bin/env python3
"""
extract_prs.py — Local Press Release Extractor & Whole-File Batcher (0 LLM Tokens)
===================================================================================
Part of the PR Editor Agent newsroom automation pipeline.

What this script does:
1. Scans `unedited/` for `.docx` and `.pdf` files (ignoring subfolders & temp lock files).
2. Extracts ONLY text and table rows (ignores logos, watermarks, photos, and signatures).
3. Screens out unreadable files (scanned image-only PDFs, password-locked PDFs,
   legacy broken/Bijoy non-UTF-8 fonts, corrupted files, or >15,000-word booklets)
   and moves them safely to `unedited/needs_check/` with a reason logged in `log.txt`.
4. Groups valid PRs into a WHOLE-FILE batch (never cutting a PR across two batches):
   - Standard batch: up to 8 files OR 5,500 cumulative words.
   - Oversized solo batch: 1 file alone if it is between 3,000 and 15,000 words.
5. Writes `.staging/batch_in.txt` and `.staging/batch_manifest.json` in UTF-8 so the
   OpenCode agent can read all PRs in one call without Windows/Linux terminal encoding bugs.

Works identically on Linux, macOS, and Windows.
"""

from __future__ import annotations

import datetime
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

# ---------------------------------------------------------------------------
# 1. PATHS & BATCH LIMITS (All paths use pathlib.Path for Linux + Windows)
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent

UNEDITED_DIR = PROJECT_ROOT / "unedited"
ARCHIVED_DIR = UNEDITED_DIR / "archived"
NEEDS_CHECK_DIR = UNEDITED_DIR / "needs_check"
EDITED_DIR = PROJECT_ROOT / "edited"
STAGING_DIR = PROJECT_ROOT / ".staging"
LOG_FILE = PROJECT_ROOT / "log.txt"

BATCH_IN_FILE = STAGING_DIR / "batch_in.txt"
BATCH_MANIFEST_FILE = STAGING_DIR / "batch_manifest.json"

# Batching thresholds (whole files only; a PR is NEVER split mid-document)
MAX_FILES_PER_BATCH = 8
MAX_WORDS_STANDARD_BATCH = 5_500
SOLO_BATCH_WORD_THRESHOLD = 3_000
MAX_WORDS_SINGLE_FILE = 15_000
MIN_WORDS_VALID_PR = 15

SUPPORTED_EXTENSIONS = {".docx", ".pdf"}


# ---------------------------------------------------------------------------
# 2. AUTO-DETECT LOCAL .venv IF SYSTEM PYTHON LACKS DEPENDENCIES
# ---------------------------------------------------------------------------
def ensure_dependencies_or_reexec_venv() -> None:
    """
    If `python-docx` or `pymupdf` is missing from the active Python interpreter,
    check whether a project `.venv` exists (Linux `.venv/bin/python` or Windows
    `.venv\\Scripts\\python.exe`) and seamlessly re-run inside it.
    """
    try:
        import docx  # noqa: F401
        try:
            import pymupdf  # noqa: F401
        except ImportError:
            import fitz  # noqa: F401
        return
    except ImportError:
        pass

    venv_dir = (PROJECT_ROOT / ".venv").resolve()
    # Avoid infinite recursion if we are already running inside `.venv`
    if Path(sys.prefix).resolve() != venv_dir:
        venv_candidates = [
            PROJECT_ROOT / ".venv" / "Scripts" / "python.exe",  # Windows
            PROJECT_ROOT / ".venv" / "bin" / "python",          # Linux / macOS (keep symlink intact!)
        ]
        for candidate in venv_candidates:
            if candidate.exists():
                result = subprocess.run([str(candidate), *sys.argv], check=False)
                sys.exit(result.returncode)

    print(
        "DEPENDENCY_ERROR: Missing `python-docx` or `pymupdf`.\n"
        "Please install them once:\n"
        "  Linux:   python3 -m venv .venv && .venv/bin/pip install -r requirements.txt\n"
        "  Windows: python -m venv .venv && .venv\\Scripts\\pip install -r requirements.txt"
    )
    sys.exit(2)


ensure_dependencies_or_reexec_venv()

import docx  # noqa: E402
from docx.table import Table  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402
try:
    import pymupdf  # noqa: E402
except ImportError:  # pragma: no cover - fallback for older PyMuPDF < 1.24
    import fitz as pymupdf  # type: ignore[no-redef]  # noqa: E402


# ---------------------------------------------------------------------------
# 3. LOGGING & FILE HOUSEKEEPING HELPERS
# ---------------------------------------------------------------------------
def ascii_safe(text: str) -> str:
    """Ensure stdout/stderr messages stay strictly ASCII on Windows cp1252 consoles."""
    return text.encode("ascii", "backslashreplace").decode("ascii")


def ensure_directories() -> None:
    """Create all project folders if they do not exist yet."""
    for folder in (UNEDITED_DIR, ARCHIVED_DIR, NEEDS_CHECK_DIR, EDITED_DIR, STAGING_DIR):
        folder.mkdir(parents=True, exist_ok=True)


def write_log(status: str, filename: str, detail: str) -> None:
    """Append a single UTF-8 timestamped status line to `log.txt`."""
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {status:<12} | {filename} -> {detail}\n"
    with LOG_FILE.open("a", encoding="utf-8") as fh:
        fh.write(line)


def safe_move(src: Path, dest_dir: Path) -> Path:
    """
    Move `src` into `dest_dir` without overwriting an existing file of the same name.
    Appends a timestamp if a collision occurs.
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / src.name
    if target.exists():
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        target = dest_dir / f"{src.stem}_{stamp}{src.suffix}"
    shutil.move(str(src), str(target))
    return target


def choose_target_txt_name(source_file: Path, reserved_names: set[str]) -> str:
    """
    Keep the original base filename (e.g. `budget_pr.docx` -> `budget_pr.txt`).
    If `edited/budget_pr.txt` already exists or another file in the same batch has
    the same stem (e.g. both `.docx` and `.pdf`), append suffix cleanly.
    """
    base_candidate = f"{source_file.stem}.txt"
    if base_candidate not in reserved_names and not (EDITED_DIR / base_candidate).exists():
        reserved_names.add(base_candidate)
        return base_candidate

    ext_tag = source_file.suffix.lstrip(".").lower()
    ext_candidate = f"{source_file.stem}_{ext_tag}.txt"
    if ext_candidate not in reserved_names and not (EDITED_DIR / ext_candidate).exists():
        reserved_names.add(ext_candidate)
        return ext_candidate

    counter = 2
    while True:
        numbered = f"{source_file.stem}_{counter}.txt"
        if numbered not in reserved_names and not (EDITED_DIR / numbered).exists():
            reserved_names.add(numbered)
            return numbered
        counter += 1


# ---------------------------------------------------------------------------
# 4. TEXT HEALTH & ENCODING VALIDATION
# ---------------------------------------------------------------------------
# Characters commonly produced when legacy non-UTF-8 Bengali fonts (e.g. SutonnyMJ/Bijoy)
# or broken PDF glyph maps are extracted without Unicode tables.
LEGACY_GARBLED_CHARS = set("†‡ˆ‰Š‹ŒŽ™š›œžŸ¡¢¤¥¦§¨©ª«¬®¯°±²³´µ¶·¸¹º»¼½¾¿")


def clean_whitespace(text: str) -> str:
    """Normalise blank lines and horizontal whitespace while keeping paragraph breaks."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\u00a0", " ")
    cleaned_lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
    collapsed = "\n".join(cleaned_lines)
    collapsed = re.sub(r"\n{3,}", "\n\n", collapsed)
    return collapsed.strip()


def count_words(text: str) -> int:
    """Count space-separated tokens (works across both English and UTF-8 Bengali)."""
    return len(text.split())


def check_text_health(text: str) -> tuple[bool, str]:
    """
    Inspect extracted text for common failure modes:
    - Too few words (scanned image-only PDF or blank document)
    - High ratio of Private Use Area / replacement / legacy Bijoy ANSI glyph junk
    - Extreme length (>15,000 words, e.g. full annual report booklet)
    Returns `(is_valid, failure_reason)`.
    """
    words = count_words(text)
    if words < MIN_WORDS_VALID_PR:
        return (
            False,
            f"Too little selectable text ({words} words; likely scanned image PDF or empty file)",
        )

    if words > MAX_WORDS_SINGLE_FILE:
        return (
            False,
            f"Exceeds {MAX_WORDS_SINGLE_FILE:,}-word single-PR cap ({words:,} words)",
        )

    non_space_chars = [ch for ch in text if not ch.isspace()]
    if not non_space_chars:
        return False, "No readable characters extracted"

    total = len(non_space_chars)
    pua_or_replacement = sum(
        1 for ch in non_space_chars if ch == "\ufffd" or ("\ue000" <= ch <= "\uf8ff")
    )
    legacy_noise = sum(
        1
        for ch in non_space_chars
        if ch in LEGACY_GARBLED_CHARS or ("\u00c0" <= ch <= "\u00ff")
    )

    if pua_or_replacement / total > 0.03:
        return (
            False,
            "Broken PDF font glyph map (unmapped Unicode / replacement characters detected)",
        )

    if (pua_or_replacement + legacy_noise) / total > 0.08:
        return (
            False,
            "Likely non-UTF-8 legacy font encoding (e.g. unconverted Bijoy ANSI; convert to UTF-8 first)",
        )

    return True, "OK"


# ---------------------------------------------------------------------------
# 5. DOCX & PDF TEXT EXTRACTORS (Text + Tables Only; All Images Ignored)
# ---------------------------------------------------------------------------
def format_docx_table(table: Table) -> str:
    """Convert a Word table into compact pipe-separated plain-text rows."""
    rows_out: list[str] = []
    for row in table.rows:
        cells_text: list[str] = []
        seen_tc_ids: set[int] = set()
        for cell in row.cells:
            # Skip duplicate references created by horizontally merged Word cells
            tc_id = id(cell._tc)
            if tc_id in seen_tc_ids:
                continue
            seen_tc_ids.add(tc_id)
            val = " ".join(cell.text.split())
            if val:
                cells_text.append(val)
        if cells_text:
            rows_out.append(" | ".join(cells_text))
    if not rows_out:
        return ""
    return "[Table]\n" + "\n".join(rows_out) + "\n[/Table]"


def extract_docx_text(file_path: Path) -> str:
    """
    Extract letterhead header text, headings, paragraphs, and tables from a `.docx` file.
    Ignores all embedded images, logos, shapes, watermarks, and signature PNGs.
    """
    document = docx.Document(str(file_path))
    parts: list[str] = []

    # 1. Capture unique top-of-document header lines (often holds sender name & date)
    header_lines: list[str] = []
    seen_headers: set[str] = set()
    for section in document.sections:
        candidate_headers = [section.header]
        if section.different_first_page_header_footer:
            candidate_headers.insert(0, section.first_page_header)
        for hdr in candidate_headers:
            if hdr is None:
                continue
            for para in hdr.paragraphs:
                line = " ".join(para.text.split())
                if line and line not in seen_headers:
                    seen_headers.add(line)
                    header_lines.append(line)

    if header_lines:
        parts.append("[Letterhead / Header]\n" + "\n".join(header_lines))

    # 2. Extract body paragraphs and tables in reading order
    if hasattr(document, "iter_inner_content"):
        for item in document.iter_inner_content():
            if isinstance(item, Paragraph):
                line = item.text.strip()
                if line:
                    parts.append(line)
            elif isinstance(item, Table):
                tbl_text = format_docx_table(item)
                if tbl_text:
                    parts.append(tbl_text)
    else:
        for para in document.paragraphs:
            if para.text.strip():
                parts.append(para.text.strip())
        for tbl in document.tables:
            tbl_text = format_docx_table(tbl)
            if tbl_text:
                parts.append(tbl_text)

    return clean_whitespace("\n\n".join(parts))


def extract_pdf_text(file_path: Path) -> str:
    """
    Extract selectable text in reading order from a `.pdf` file using PyMuPDF.
    Completely ignores embedded images, scanned bitmaps, logos, and signatures.
    """
    with pymupdf.open(str(file_path)) as pdf_doc:
        if pdf_doc.needs_pass:
            raise ValueError("Password-protected PDF")

        pages_text: list[str] = []
        for page in pdf_doc:
            # `sort=True` orders blocks top-to-bottom, left-to-right (preserves headings & rows)
            page_str = page.get_text("text", sort=True)
            if page_str and page_str.strip():
                pages_text.append(page_str.strip())

    return clean_whitespace("\n\n".join(pages_text))


# ---------------------------------------------------------------------------
# 6. CANDIDATE DISCOVERY & WHOLE-FILE BATCH BUILDER
# ---------------------------------------------------------------------------
def list_candidate_files() -> list[Path]:
    """
    Return sorted `.docx` and `.pdf` files directly inside `unedited/`.
    Skips subfolders (`archived/`, `needs_check/`), hidden dotfiles, and MS Word
    temporary lock files (`~$filename.docx`).
    """
    candidates: list[Path] = []
    for entry in sorted(UNEDITED_DIR.iterdir(), key=lambda p: p.name.lower()):
        if not entry.is_file():
            continue
        if entry.name.startswith(".") or entry.name.startswith("~$"):
            continue
        if entry.suffix.lower() in SUPPORTED_EXTENSIONS:
            candidates.append(entry)
    return candidates


def main() -> int:
    ensure_directories()

    candidates = list_candidate_files()
    if not candidates:
        # Clean up any leftover staging files if unedited/ is empty
        for stale in (BATCH_IN_FILE, BATCH_MANIFEST_FILE):
            if stale.exists():
                stale.unlink()
        print("STATUS: NO_PENDING_FILES")
        print("No .docx or .pdf files waiting in unedited/.")
        return 0

    batch_items: list[dict] = []
    moved_needs_check: list[tuple[str, str]] = []
    reserved_targets: set[str] = set()
    cumulative_words = 0
    deferred_count = 0

    for idx, file_path in enumerate(candidates):
        # Extract raw text safely
        try:
            if file_path.suffix.lower() == ".docx":
                extracted_text = extract_docx_text(file_path)
            else:
                extracted_text = extract_pdf_text(file_path)
        except Exception as exc:
            reason = f"Extraction failed ({type(exc).__name__}: {exc})"
            safe_move(file_path, NEEDS_CHECK_DIR)
            write_log("NEEDS_CHECK", file_path.name, f"unedited/needs_check/ ({reason})")
            moved_needs_check.append((file_path.name, reason))
            continue

        # Validate extracted text health
        is_healthy, health_reason = check_text_health(extracted_text)
        if not is_healthy:
            safe_move(file_path, NEEDS_CHECK_DIR)
            write_log("NEEDS_CHECK", file_path.name, f"unedited/needs_check/ ({health_reason})")
            moved_needs_check.append((file_path.name, health_reason))
            continue

        words = count_words(extracted_text)

        # Whole-file batching rules (NEVER split a PR across batches):
        # Rule A: Oversized PR (3,000 to 15,000 words) gets its own solo batch.
        if words >= SOLO_BATCH_WORD_THRESHOLD:
            if not batch_items:
                target_txt = choose_target_txt_name(file_path, reserved_targets)
                batch_items.append(
                    {
                        "id": "01",
                        "source": file_path.name,
                        "target": target_txt,
                        "words": words,
                        "text": extracted_text,
                    }
                )
                cumulative_words += words
                deferred_count = len(candidates) - (idx + 1)
                break
            else:
                # Current batch already has files; leave this large PR + remaining files for next batch
                deferred_count = len(candidates) - idx
                break

        # Rule B: Standard batch caps (up to 8 files OR 5,500 cumulative words)
        if batch_items and (
            len(batch_items) >= MAX_FILES_PER_BATCH
            or (cumulative_words + words) > MAX_WORDS_STANDARD_BATCH
        ):
            deferred_count = len(candidates) - idx
            break

        item_id = f"{len(batch_items) + 1:02d}"
        target_txt = choose_target_txt_name(file_path, reserved_targets)
        batch_items.append(
            {
                "id": item_id,
                "source": file_path.name,
                "target": target_txt,
                "words": words,
                "text": extracted_text,
            }
        )
        cumulative_words += words

    # Handle edge case where EVERY file in unedited/ failed validation and moved to needs_check/
    if not batch_items:
        for stale in (BATCH_IN_FILE, BATCH_MANIFEST_FILE):
            if stale.exists():
                stale.unlink()
        print("STATUS: NO_VALID_FILES_IN_BATCH")
        print(f"Moved {len(moved_needs_check)} file(s) to unedited/needs_check/.")
        for fname, reason in moved_needs_check:
            print(f"  - {ascii_safe(fname)}: {ascii_safe(reason)}")
        return 0

    # Write `.staging/batch_in.txt` with strict boundary tags (UTF-8)
    blocks: list[str] = []
    manifest_records: list[dict] = []

    for item in batch_items:
        header = (
            f"<<<PR_START | id: {item['id']} | source: {item['source']} "
            f"| target: {item['target']} | words: {item['words']}>>>"
        )
        footer = f"<<<PR_END | id: {item['id']}>>>"
        blocks.append(f"{header}\n{item['text']}\n{footer}")
        manifest_records.append(
            {
                "id": item["id"],
                "source": item["source"],
                "target": item["target"],
                "words": item["words"],
            }
        )
        write_log(
            "EXTRACT_OK",
            item["source"],
            f".staging/batch_in.txt [id={item['id']}, target={item['target']}, {item['words']} words]",
        )

    BATCH_IN_FILE.write_text("\n\n".join(blocks) + "\n", encoding="utf-8")
    BATCH_MANIFEST_FILE.write_text(
        json.dumps(
            {
                "created_at": datetime.datetime.now().isoformat(timespec="seconds"),
                "batch_count": len(manifest_records),
                "total_words": cumulative_words,
                "remaining_in_unedited": deferred_count,
                "items": manifest_records,
            },
            indent=2,
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )

    # Print plain ASCII summary (safe for both Windows CMD/PowerShell and Linux terminals)
    print("STATUS: BATCH_READY")
    print(f"Extracted {len(batch_items)} PR(s) ({cumulative_words} total words) -> .staging/batch_in.txt")
    print(f"Remaining unprocessed files waiting for later batch(es): {deferred_count}")
    if moved_needs_check:
        print(f"Moved {len(moved_needs_check)} problematic file(s) -> unedited/needs_check/ (see log.txt)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
