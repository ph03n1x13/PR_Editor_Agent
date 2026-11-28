# PR Editor Agent — Automated Newsroom Press Release Desk

A lightweight, cross-platform (**Linux, macOS & Windows**) hybrid Python + [OpenCode](https://opencode.ai) pipeline that converts raw **English and UTF-8 Bengali** press releases (`.docx` and `.pdf`) into clean **British English** news stories (`.txt` in `edited/` + formatted newsroom `.docx` in `edited/docx/`), governed by `style_guide.md`.

- **~90% lower LLM token & API usage:** Deterministic local Python scripts handle all binary `.docx`/`.pdf` text/table extraction, image/logo stripping, scanned-file screening, whole-file batching, atomic archiving, and formatted Word (`.docx`) generation at **`0` LLM tokens**.
- **Journalistic safeguards built in:** Zero fabrication, zero silent figure fixes, automatic Bengali proper-noun transliteration flags (`[বাংলা]`), and interactive **Hidden Hard-News Radar** when a routine PR buries major public-interest disclosures.

For full architecture diagrams, token math, cost tables, and scaling plans, read **`project_details.md`**.

---

## 1. Setup on Any PC (Linux, macOS & Windows)

### Step A: Clone & Create Local Python Environment
Open a terminal inside `PR_Editor_Agent`:

**Linux / macOS:**
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

**Windows (PowerShell or Command Prompt):**
```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
```
*(All scripts in `scripts/` automatically detect `.venv` on both Linux and Windows—you never need to manually activate `.venv` in daily use.)*

---

### Step B: Configure Your Model & API Key in OpenCode

You have two safe ways to connect your LLM provider (such as Google Gemini, OpenAI, Anthropic, or OpenRouter). **Neither method commits your API key to Git:**

#### Option 1 — Interactive `/connect` (Recommended)
1. Launch `opencode` inside this folder.
2. Run `/connect`, choose your provider (e.g. **Google**), and paste your API key (saved securely in your local user profile outside the repo).
3. Run `/models` to select your preferred model.

#### Option 2 — Local `.env` + `opencode.json` (Gitignored Templates Included)
Copy the included templates and add your own key locally (both `.env` and `opencode.json` are excluded in `.gitignore`):

**Linux / macOS:**
```bash
cp .env.example .env
cp opencode.json.example opencode.json
```

**Windows (PowerShell):**
```powershell
Copy-Item .env.example .env
Copy-Item opencode.json.example opencode.json
```
Edit `.env` to set `GEMINI_API_KEY` (and ensure `.env` variables are loaded in your shell environment before launching `opencode`), or edit `opencode.json` directly for your local machine.

---

## 2. Daily Workflow

1. **Drop raw PRs** (`.docx` and `.pdf` in English or UTF-8 Bengali) into **`unedited/`**.
   *(If a Bengali document uses legacy non-UTF-8 Bijoy encoding, convert it to Unicode UTF-8 first.)*
2. Start **OpenCode** in this directory:
   ```bash
   opencode
   ```
3. Run the batch editing command:
   ```text
   /edit-prs
   ```
   - Extracts and edits up to **8 whole PRs per batch** (lowest token & RPD quota cost).
   - Pauses with an interactive choice popup if a routine PR hides a bigger hard-news angle.
   - Saves clean `.txt` files to **`edited/`**, exports formatted newsroom Word documents (A4, Times New Roman 12pt, styled statistics & verification boxes with Bengali font support) to **`edited/docx/`**, and archives originals into **`unedited/archived/`**.
   - Moves scanned image-only PDFs, corrupted files, or >15,000-word booklets to **`unedited/needs_check/`** and logs every action in **`log.txt`**.
4. **If more than 8 PRs are waiting:**
   - Run `/new` (fresh zero-bloat context) then `/edit-prs`, **or** run `/edit-prs all` to process every batch automatically.

---

## 3. Standalone `.txt` -> `.docx` Converter (`0` Tokens)

`/edit-prs` exports `edited/docx/*.docx` automatically, and you can also run `scripts/export_docx.py` anytime from a terminal (e.g. after manually tweaking a `.txt` file or to export clean story-only Word files without editor flags):

**Linux / macOS:**
```bash
python3 scripts/export_docx.py            # Convert new or modified .txt files -> edited/docx/
python3 scripts/export_docx.py --clean    # Story-only .docx (omits <statistics> & TO CHECK boxes)
python3 scripts/export_docx.py --force    # Force-regenerate all .docx files
```

**Windows:**
```powershell
python scripts/export_docx.py
python scripts/export_docx.py --clean
python scripts/export_docx.py --force
```

---

## 4. Customising House Style

Edit **`style_guide.md`** in any text editor whenever your newsroom updates spelling rules, banned phrases, currency conventions, or structure guidelines. Changes take effect immediately on the next `/edit-prs` run.
