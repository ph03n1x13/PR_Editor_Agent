---
description: Extract, edit, and archive pending press releases from unedited/ into British English .txt and .docx files
agent: build
---

Run the PR Editor Agent batch editing workflow strictly following these steps:

1. **Extract next whole-file batch locally (0 LLM tokens on file parsing):**
   - Check `<env>` platform: run `python3 scripts/extract_prs.py` on Linux/macOS, or `python scripts/extract_prs.py` on Windows.
   - Never use `read` directly on raw `.docx` or `.pdf` files inside `unedited/`.
   - If the output says `STATUS: NO_PENDING_FILES` or `STATUS: NO_VALID_FILES_IN_BATCH`, report the status (and any files moved to `unedited/needs_check/`) concisely and stop.

2. **Load styleguide & extracted batch in parallel:**
   - Call `read` on `style_guide.md` (unless already read in this session) and `.staging/batch_in.txt` in parallel.

3. **Editorial Triage — Hidden Hard-News Radar (Interactive Pause):**
   - Inspect every PR (`<<<PR_START ...>>>` block) in `.staging/batch_in.txt` before writing output.
   - Check whether any routine/ceremonial PR buries a major public-interest story (e.g., documented allegations of pollution/corruption, regulatory action, policy change, or startling official data cited by a guest or attached table).
   - If one or more PRs contain a buried hard-news angle, call the `question` tool **once** (grouping all such PRs in this batch) presenting:
     1. Lead with the buried hard-news angle (with attribution + missing-reply flag if an entity is accused)
     2. Lead with the standard PR/event angle
   - Wait for the editor's choice before drafting those items. If all PRs in the batch are straightforward, proceed directly without pausing.

4. **Edit & Translate All Batch Items into `.staging/batch_out.txt`:**
   - Convert every PR (whether source is English or UTF-8 Bengali) into crisp **British English** news copy governed strictly by `style_guide.md`.
   - Respect any extra instructions passed via `$ARGUMENTS` (unless `$ARGUMENTS` is simply `all`).
   - Do **not** invent, alter, or silently "fix" any figure, date, quote, name, or designation.
   - Include `<statistics>...</statistics>` when figures appear in the story, followed by `---` and `TO CHECK / MISSING DATA & FLAGS:` (recording missing 5W1H facts, figure/date inconsistencies, missing right of reply, and uncertain Bengali-to-English name spellings alongside original `[বাংলা]` script).
   - Write **all** edited stories for this batch in **one single `write` call** to `.staging/batch_out.txt`, wrapping each story in exact markers matching `.staging/batch_in.txt`:
     ```text
     <<<OUT_START | id: 01 | source: example.docx | target: example.txt>>>
     [Headline]

     [Edited British English story + <statistics> + TO CHECK / MISSING DATA & FLAGS]
     <<<OUT_END | id: 01>>>
     ```

5. **Save `.txt` + `.docx` files & archive originals atomically:**
   - Run `python3 scripts/save_prs.py` (Linux/macOS) or `python scripts/save_prs.py` (Windows) once (pass `--clean` if `$ARGUMENTS` explicitly asks for story-only `.docx` without stats/flags).
   - `save_prs.py` automatically writes `edited/<target>.txt`, exports formatted Word files into `edited/docx/<stem>.docx` (`0` extra LLM turns/tokens), and moves originals to `unedited/archived/`.
   - If `STATUS: PARTIAL_SAVE_ERROR` occurs, inspect the error, fix `.staging/batch_out.txt`, and re-run `save_prs.py`.

6. **Finish or Loop:**
   - If `$ARGUMENTS` contains `all` and `Remaining unprocessed files in unedited/` is greater than `0`, repeat Steps 1–5 until `0` remain.
   - Otherwise, reply concisely with:
     - List of `.txt` files written to `edited/` and `.docx` files exported to `edited/docx/` (plus 1-line note on any critical flags).
     - Any problematic files moved to `unedited/needs_check/`.
     - How many files remain in `unedited/` (if `> 0`, remind the user to run `/new` then `/edit-prs` to keep token usage minimal).
