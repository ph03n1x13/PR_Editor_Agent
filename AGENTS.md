# PR Editor Agent — Agent Rules (`AGENTS.md`)

Automated press-release editing desk (English & UTF-8 Bengali `.docx`/`.pdf` inputs -> **British English** `.txt` + formatted newsroom `.docx` outputs).

## Key Reference Files
- `project_details.md` — Full architecture, batch protocol, token math, and cross-platform rules. Read before modifying code or workflow.
- `style_guide.md` — Mandatory British English & newsroom house stylebook.

## Strict Operational Rules
1. **Never open `.docx` or `.pdf` files in `unedited/` directly with LLM tools.** Always extract via `scripts/extract_prs.py` (`python3` on Linux/macOS, `python` on Windows) and save via `scripts/save_prs.py` (which also auto-exports formatted `.docx` files into `edited/docx/` via `scripts/export_docx.py`).
2. **All outputs must be in British English** (`organisation`, `programme`, `per cent`, `Tk5,000 crore`), even when the source PR is in UTF-8 Bengali.
3. **Zero fabrication & zero silent corrections.** Use only facts, quotes, names, designations, dates, and figures present in the source PR. Flag every inconsistency, missing 5W1H detail, missing right of reply, or uncertain Bengali proper-noun transliteration (with original `[বাংলা]` text) in the story's `TO CHECK / MISSING DATA & FLAGS` section.
4. **Hidden Hard-News Radar:** If a routine PR buries major public-interest news or documented allegations, pause with the `question` tool so the editor chooses the angle.
5. **Cross-Platform Safety (Linux + Windows):** If editing Python scripts, use `pathlib.Path` exclusively, pass `encoding="utf-8"` on all file I/O, and never print Bengali characters to terminal stdout.
