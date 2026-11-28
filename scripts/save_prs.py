#!/usr/bin/env python3
"""
save_prs.py — Batch Splitter, Atomic `.txt` + `.docx` Writer & Original Archiver
=================================================================================
Part of the PR Editor Agent newsroom automation pipeline.

What this script does:
1. Reads `.staging/batch_manifest.json` and `.staging/batch_out.txt` (written by the agent).
2. Splits `.staging/batch_out.txt` using `<<<OUT_START ...>>>` and `<<<OUT_END ...>>>` markers.
3. Validates every expected PR from the manifest:
   - Writes clean UTF-8 British English copy into `edited/<target>.txt`.
   - ONLY AFTER verifying `edited/<target>.txt` exists and is non-empty, moves the
     original `.docx`/`.pdf` from `unedited/` into `unedited/archived/`.
   - Automatically exports formatted newsroom `.docx` files into `edited/docx/` (0 tokens).
   - Records `EDITED_OK`, `DOCX_OK`, or `SAVE_ERROR` in `log.txt`.
4. Deletes `.staging/` batch files once all items in the batch succeed.
5. Prints how many unprocessed files still remain in `unedited/`.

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
# 1. PATHS (pathlib.Path for 100% Linux + Windows parity)
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent

UNEDITED_DIR = PROJECT_ROOT / "unedited"
ARCHIVED_DIR = UNEDITED_DIR / "archived"
EDITED_DIR = PROJECT_ROOT / "edited"
DOCX_DIR = EDITED_DIR / "docx"
STAGING_DIR = PROJECT_ROOT / ".staging"
LOG_FILE = PROJECT_ROOT / "log.txt"


# ---------------------------------------------------------------------------
# 1b. AUTO-DETECT LOCAL .venv IF SYSTEM PYTHON LACKS `python-docx`
# ---------------------------------------------------------------------------
def ensure_docx_or_reexec_venv() -> None:
    """Re-execute inside `.venv` automatically if system Python lacks `python-docx`."""
    try:
        import docx  # noqa: F401
        return
    except ImportError:
        pass

    venv_dir = (PROJECT_ROOT / ".venv").resolve()
    if Path(sys.prefix).resolve() != venv_dir:
        venv_candidates = [
            PROJECT_ROOT / ".venv" / "Scripts" / "python.exe",  # Windows
            PROJECT_ROOT / ".venv" / "bin" / "python",          # Linux / macOS
        ]
        for candidate in venv_candidates:
            if candidate.exists():
                result = subprocess.run([str(candidate), *sys.argv], check=False)
                sys.exit(result.returncode)

    print(
        "DEPENDENCY_ERROR: Missing `python-docx`.\n"
        "Please install dependencies once:\n"
        "  Linux:   python3 -m venv .venv && .venv/bin/pip install -r requirements.txt\n"
        "  Windows: python -m venv .venv && .venv\\Scripts\\pip install -r requirements.txt"
    )
    sys.exit(2)


ensure_docx_or_reexec_venv()

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from export_docx import ascii_safe, convert_txt_files  # noqa: E402

BATCH_IN_FILE = STAGING_DIR / "batch_in.txt"
BATCH_MANIFEST_FILE = STAGING_DIR / "batch_manifest.json"
BATCH_OUT_FILE = STAGING_DIR / "batch_out.txt"

SUPPORTED_EXTENSIONS = {".docx", ".pdf"}

# Regex matching blocks formatted as:
# <<<OUT_START | id: 01 | source: foo.docx | target: foo.txt>>>
# ...edited copy...
# <<<OUT_END | id: 01>>>   (also accepts `<<<OUT_END>>>` without `| id:`)
OUT_BLOCK_PATTERN = re.compile(
    r"<<<OUT_START\s*\|([^>]+)>>>\s*\n(.*?)\n<<<OUT_END(?:\s*\|[^>]*)?>>>",
    re.DOTALL,
)


# ---------------------------------------------------------------------------
# 2. LOGGING & FILE HELPERS
# ---------------------------------------------------------------------------
def write_log(status: str, filename: str, detail: str) -> None:
    """Append a UTF-8 timestamped status line to `log.txt`."""
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {status:<12} | {filename} -> {detail}\n"
    with LOG_FILE.open("a", encoding="utf-8") as fh:
        fh.write(line)


def safe_archive(src: Path, archive_dir: Path) -> Path:
    """Move processed source file to `unedited/archived/` without overwriting."""
    archive_dir.mkdir(parents=True, exist_ok=True)
    dest = archive_dir / src.name
    if dest.exists():
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = archive_dir / f"{src.stem}_{stamp}{src.suffix}"
    shutil.move(str(src), str(dest))
    return dest


def parse_header_fields(raw_meta: str) -> dict[str, str]:
    """Parse `id: 01 | source: foo.docx | target: foo.txt` into a dict."""
    fields: dict[str, str] = {}
    for chunk in raw_meta.split("|"):
        if ":" in chunk:
            key, val = chunk.split(":", 1)
            fields[key.strip().lower()] = val.strip()
    return fields


def count_remaining_unedited() -> int:
    """Count remaining unprocessed `.docx`/`.pdf` files in `unedited/`."""
    if not UNEDITED_DIR.exists():
        return 0
    return sum(
        1
        for p in UNEDITED_DIR.iterdir()
        if p.is_file()
        and not p.name.startswith(".")
        and not p.name.startswith("~$")
        and p.suffix.lower() in SUPPORTED_EXTENSIONS
    )


# ---------------------------------------------------------------------------
# 3. MAIN SPLIT, VALIDATE & ATOMIC SAVE ROUTINE
# ---------------------------------------------------------------------------
def main() -> int:
    clean_docx = "--clean" in sys.argv[1:]
    skip_docx = "--no-docx" in sys.argv[1:]

    EDITED_DIR.mkdir(parents=True, exist_ok=True)
    DOCX_DIR.mkdir(parents=True, exist_ok=True)
    ARCHIVED_DIR.mkdir(parents=True, exist_ok=True)

    if not BATCH_MANIFEST_FILE.exists():
        print("STATUS: ERROR_NO_MANIFEST")
        print("Missing .staging/batch_manifest.json. Run extract_prs.py first.")
        return 1

    if not BATCH_OUT_FILE.exists():
        print("STATUS: ERROR_NO_BATCH_OUT")
        print("Missing .staging/batch_out.txt. Write edited batch output before calling save_prs.py.")
        return 1

    manifest_data = json.loads(BATCH_MANIFEST_FILE.read_text(encoding="utf-8"))
    expected_items: list[dict] = manifest_data.get("items", [])
    raw_output = BATCH_OUT_FILE.read_text(encoding="utf-8").replace("\r\n", "\n")

    # Parse all output blocks keyed by both `id` and `source` for resilient matching
    by_id: dict[str, str] = {}
    by_source: dict[str, str] = {}

    for match in OUT_BLOCK_PATTERN.finditer(raw_output):
        meta = parse_header_fields(match.group(1))
        body = match.group(2).strip()
        if "id" in meta:
            by_id[meta["id"].zfill(2)] = body
        if "source" in meta:
            by_source[meta["source"]] = body

    saved_count = 0
    saved_txt_paths: list[Path] = []
    failed_items: list[str] = []

    for item in expected_items:
        item_id = str(item["id"]).zfill(2)
        source_name = item["source"]
        target_name = item["target"]

        edited_body = by_id.get(item_id) or by_source.get(source_name)
        if not edited_body or len(edited_body.split()) < 10:
            msg = "Missing or empty <<<OUT_START...>>> block in batch_out.txt; original kept in unedited/"
            write_log("SAVE_ERROR", source_name, msg)
            failed_items.append(source_name)
            continue

        target_path = EDITED_DIR / target_name
        try:
            target_path.write_text(edited_body + "\n", encoding="utf-8")
        except Exception as exc:
            msg = f"Failed writing edited/{target_name} ({type(exc).__name__}: {exc})"
            write_log("SAVE_ERROR", source_name, msg)
            failed_items.append(source_name)
            continue

        # Atomic safety check: verify output file exists and has > 0 bytes before archiving source
        if not target_path.is_file() or target_path.stat().st_size == 0:
            msg = f"Verification failed for edited/{target_name}; original kept in unedited/"
            write_log("SAVE_ERROR", source_name, msg)
            failed_items.append(source_name)
            continue

        source_path = UNEDITED_DIR / source_name
        if source_path.is_file():
            archived_path = safe_archive(source_path, ARCHIVED_DIR)
            archive_note = f"archived -> unedited/archived/{archived_path.name}"
        else:
            archive_note = "source already moved"

        write_log("EDITED_OK", source_name, f"edited/{target_name} ({archive_note})")
        saved_count += 1
        saved_txt_paths.append(target_path)

    # Automatically export formatted newsroom .docx files to edited/docx/ (0 LLM tokens)
    docx_converted = 0
    docx_failures: list[tuple[str, str]] = []
    if saved_txt_paths and not skip_docx:
        docx_converted, _, docx_failures = convert_txt_files(
            saved_txt_paths,
            output_dir=DOCX_DIR,
            clean=clean_docx,
            force=True,
            log_action=True,
        )

    # Clean up staging files ONLY if every item in the batch succeeded
    if not failed_items:
        for temp_file in (BATCH_IN_FILE, BATCH_OUT_FILE, BATCH_MANIFEST_FILE):
            if temp_file.exists():
                temp_file.unlink()

    remaining = count_remaining_unedited()

    if failed_items:
        print("STATUS: PARTIAL_SAVE_ERROR")
        print(f"Saved {saved_count}/{len(expected_items)} .txt file(s) to edited/ ({docx_converted} .docx in edited/docx/).")
        print(f"Failed ({len(failed_items)}) — originals kept safely in unedited/ (see log.txt).")
        print(f"Remaining unprocessed files in unedited/: {remaining}")
        return 1

    print("STATUS: SAVE_COMPLETE")
    if skip_docx:
        print(f"Successfully saved {saved_count} edited .txt file(s) to edited/ and archived originals.")
    else:
        mode_note = " [clean]" if clean_docx else ""
        print(
            f"Successfully saved {saved_count} .txt file(s) to edited/, "
            f"exported {docx_converted} .docx file(s) to edited/docx/{mode_note}, and archived originals."
        )
        if docx_failures:
            print(
                f"WARNING: {len(docx_failures)} .docx export(s) failed "
                f"(re-run scripts/export_docx.py after closing Word):"
            )
            for fname, reason in docx_failures:
                print(f"  - {ascii_safe(fname)}: {ascii_safe(reason)}")
    print(f"Remaining unprocessed files in unedited/: {remaining}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
