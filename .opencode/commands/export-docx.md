---
description: Convert edited .txt files in edited/ into formatted newsroom .docx files in edited/docx/
agent: build
---

Convert edited `.txt` files into formatted Word (`.docx`) documents locally without reading or rewriting story text in the LLM:

1. Check `<env>` platform and run `scripts/export_docx.py` once (`python3 scripts/export_docx.py $ARGUMENTS` on Linux/macOS, or `python scripts/export_docx.py $ARGUMENTS` on Windows).
   - Supported flags in `$ARGUMENTS`: `--clean` (story-only `.docx` without `<statistics>` or `TO CHECK` boxes), `--force` (regenerate all `.docx` files), `--output <dir>`, or specific `.txt` file paths.
2. Report the script's output status concisely (and remind the user they can also run `scripts/export_docx.py` directly in a terminal for `0` API calls and `0` tokens).
