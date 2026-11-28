#!/usr/bin/env python3
"""
export_docx.py — Local `.txt` to Formatted Newsroom `.docx` Converter (0 LLM Tokens)
====================================================================================
Part of the PR Editor Agent newsroom automation pipeline.

What this script does:
1. Reads edited British English `.txt` news stories from `edited/` (or specific files).
2. Parses the structured sections defined in `style_guide.md`:
   - Headline (16pt Bold Times New Roman) + optional Subhead (13pt Italic)
   - Story body paragraphs (12pt Times New Roman, A4 page, bold dateline e.g. `DHAKA — `)
   - `<statistics>...</statistics>` -> styled "KEY STATISTICS" box
   - `TO CHECK / MISSING DATA & FLAGS:` -> styled sub-editor verification box with
     explicit Bengali Unicode font support (`Nirmala UI`) so `[বাংলা]` never renders as boxes.
3. Writes individual `.docx` files to `edited/docx/` (keeping original base filenames).
4. Supports `--clean` to omit statistics and editor flags for pure story-only exports,
   and `--force` to regenerate all `.docx` files regardless of timestamps.

Can be invoked automatically by `save_prs.py` (0 extra LLM turns) or run standalone
anytime from Linux/macOS (`python3 scripts/export_docx.py`) or Windows (`python scripts/export_docx.py`).
"""

from __future__ import annotations

import argparse
import datetime
import re
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

# ---------------------------------------------------------------------------
# 1. PATHS (pathlib.Path exclusively for 100% Linux + Windows parity)
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent

EDITED_DIR = PROJECT_ROOT / "edited"
DOCX_DIR = EDITED_DIR / "docx"
LOG_FILE = PROJECT_ROOT / "log.txt"

IGNORED_FILENAMES = {"thumbs.db", "desktop.ini"}


# ---------------------------------------------------------------------------
# 2. AUTO-DETECT LOCAL .venv IF SYSTEM PYTHON LACKS `python-docx`
# ---------------------------------------------------------------------------
def ensure_docx_or_reexec_venv() -> None:
    """
    If `python-docx` is missing from the active Python interpreter, check whether
    a project `.venv` exists (Linux `.venv/bin/python` or Windows `.venv\\Scripts\\python.exe`)
    and seamlessly re-execute inside it.
    """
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


if __name__ == "__main__":
    ensure_docx_or_reexec_venv()

import docx  # noqa: E402
from docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Mm, Pt, RGBColor  # noqa: E402

# ---------------------------------------------------------------------------
# 3. TYPOGRAPHY & REGEX CONSTANTS
# ---------------------------------------------------------------------------
LATIN_FONT = "Times New Roman"
BANGLA_FONT = "Nirmala UI"  # Built into Windows 10/11; cleanly substituted on Linux LibreOffice

# Matches contiguous spans of Bengali Unicode (U+0980..U+09FF + Danda + ZWJ/ZWNJ)
BANGLA_SPAN_RE = re.compile(r"([\u0980-\u09FF\u0964\u0965\u200c\u200d]+)")

# Matches inline `**bold**` or `` `code` `` tokens so raw markdown delimiters never leak into Word
INLINE_TOKEN_RE = re.compile(r"(\*\*[^*\n]+\*\*|`[^`\n]+`)")

# Matches leading uppercase dateline in intro paragraph, e.g. `DHAKA — ` or `CHATTOGRAM – `
DATELINE_RE = re.compile(r"^([A-Z][A-Z\s'.]{1,30}?\s*(?:—|–|--)\s+)(.+)$", re.DOTALL)

# Matches `<statistics> ... </statistics>` block(s)
STATS_BLOCK_RE = re.compile(r"<statistics>\s*(.*?)\s*</statistics>", re.IGNORECASE | re.DOTALL)

# Matches `---` + `TO CHECK / MISSING DATA & FLAGS:` section at the bottom of edited `.txt`
FLAGS_SECTION_RE = re.compile(
    r"(?:\n\s*-{3,}\s*\n|\n)\s*TO CHECK(?:\s*/\s*MISSING DATA[^\n]*|\b[^\n]*?):?\s*\n(.*)$",
    re.IGNORECASE | re.DOTALL,
)

BULLET_PREFIX_RE = re.compile(r"^\s*(?:[-*•]|\d+\.)\s+")
HEADING_MD_PREFIX_RE = re.compile(r"^\s*#{1,6}\s*")

# Editorial callout colors
COLOR_SUBHEAD = RGBColor(0x37, 0x41, 0x51)
COLOR_STATS_TITLE = RGBColor(0x1E, 0x3A, 0x5F)
COLOR_FLAGS_TITLE = RGBColor(0x92, 0x40, 0x0E)
COLOR_BOX_TEXT = RGBColor(0x1F, 0x29, 0x37)


@dataclass
class EditedStory:
    """Structured representation of an edited `.txt` news story."""

    headline: str
    subhead: str | None
    paragraphs: list[str]
    statistics: list[str]
    flags: list[str]


# ---------------------------------------------------------------------------
# 4. LOGGING & SAFE TERMINAL HELPERS
# ---------------------------------------------------------------------------
def ascii_safe(text: str) -> str:
    """Ensure stdout/stderr messages stay strictly ASCII on Windows cp1252 consoles."""
    return text.encode("ascii", "backslashreplace").decode("ascii")


def write_log(status: str, filename: str, detail: str) -> None:
    """Append a UTF-8 timestamped status line to `log.txt`."""
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {status:<12} | {filename} -> {detail}\n"
    with LOG_FILE.open("a", encoding="utf-8") as fh:
        fh.write(line)


# ---------------------------------------------------------------------------
# 5. PARSING EDITED `.txt` FILES
# ---------------------------------------------------------------------------
def _parse_bullet_lines(raw_block: str) -> list[str]:
    """
    Parse bulleted lines inside `<statistics>` or `TO CHECK` into clean strings.
    Preserves wrapped continuation lines by joining them onto the preceding bullet.
    """
    items: list[str] = []
    any_bullet_seen = False

    for raw_line in raw_block.split("\n"):
        line = raw_line.strip()
        if not line or re.fullmatch(r"-{3,}", line):
            continue
        if BULLET_PREFIX_RE.match(line):
            any_bullet_seen = True
            cleaned = BULLET_PREFIX_RE.sub("", line, count=1).strip()
            if cleaned:
                items.append(cleaned)
        elif any_bullet_seen and items:
            items[-1] = f"{items[-1]} {line}"
        else:
            items.append(line)

    return items


def parse_edited_txt(raw_text: str, fallback_title: str = "Untitled") -> EditedStory:
    """
    Split an edited `.txt` file into Headline, optional Subhead, Body Paragraphs,
    Key Statistics, and Sub-Editor Verification Flags.
    """
    text = raw_text.replace("\r\n", "\n").replace("\r", "\n").strip()

    # 1. Extract bottom `TO CHECK / MISSING DATA & FLAGS` section if present
    flags: list[str] = []
    flags_match = FLAGS_SECTION_RE.search("\n" + text)
    if flags_match:
        flags = _parse_bullet_lines(flags_match.group(1))
        # Slice off matched flags section (adjusting index by -1 for prepended "\n")
        cut_idx = max(0, flags_match.start() - 1)
        text = text[:cut_idx].strip()

    # 2. Extract `<statistics>...</statistics>` block(s) if present
    statistics: list[str] = []
    for stat_match in STATS_BLOCK_RE.finditer(text):
        statistics.extend(_parse_bullet_lines(stat_match.group(1)))
    text = STATS_BLOCK_RE.sub("", text).strip()

    # Strip any stray trailing `---` divider left above the removed sections
    text = re.sub(r"(?:\n\s*-{3,}\s*)+\Z", "", text).strip()
    text = re.sub(r"\n{3,}", "\n\n", text)

    # 3. Parse Headline, optional Subhead, and Body Paragraphs
    blocks = [blk.strip() for blk in text.split("\n\n") if blk.strip()]
    if not blocks:
        return EditedStory(
            headline=fallback_title,
            subhead=None,
            paragraphs=[],
            statistics=statistics,
            flags=flags,
        )

    first_lines = [ln.strip() for ln in blocks[0].split("\n") if ln.strip()]
    headline = HEADING_MD_PREFIX_RE.sub("", first_lines[0]).strip() or fallback_title
    subhead: str | None = None
    paragraphs: list[str] = []

    if len(blocks) == 1:
        # Fallback if a file used single newlines without blank lines between paragraphs
        paragraphs = first_lines[1:]
    else:
        if len(first_lines) > 1:
            # Treat line 2 of block 0 as Subhead unless it clearly starts with a news dateline
            if DATELINE_RE.match(first_lines[1]):
                paragraphs.extend(first_lines[1:])
            else:
                subhead = HEADING_MD_PREFIX_RE.sub("", " ".join(first_lines[1:])).strip()

        for blk in blocks[1:]:
            for ln in blk.split("\n"):
                stripped = ln.strip()
                if stripped and not re.fullmatch(r"-{3,}", stripped):
                    paragraphs.append(stripped)

    return EditedStory(
        headline=headline,
        subhead=subhead,
        paragraphs=paragraphs,
        statistics=statistics,
        flags=flags,
    )


# ---------------------------------------------------------------------------
# 6. WORD (`python-docx`) TYPOGRAPHY & CALLOUT HELPERS
# ---------------------------------------------------------------------------
def _set_run_font(
    run: docx.text.run.Run,
    font_name: str,
    size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor | None = None,
) -> None:
    """
    Configure run font across all four OpenXML font slots (`ascii`, `hAnsi`, `eastAsia`, `cs`)
    so both British English (`Times New Roman`) and Bengali Unicode (`Nirmala UI`) render cleanly.
    """
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = color_rgb

    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:eastAsia"), font_name)
    r_fonts.set(qn("w:cs"), font_name)


def _append_script_aware_runs(
    paragraph: docx.text.paragraph.Paragraph,
    text: str,
    size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor | None = None,
) -> None:
    """
    Split `text` into Latin vs Bengali Unicode spans, assigning `Times New Roman`
    to English text and `Nirmala UI` to Bengali script (`[বাংলা]`).
    """
    if not text:
        return

    for idx, chunk in enumerate(BANGLA_SPAN_RE.split(text)):
        if not chunk:
            continue
        is_bangla = idx % 2 == 1
        chosen_font = BANGLA_FONT if is_bangla else LATIN_FONT
        run = paragraph.add_run(chunk)
        _set_run_font(
            run,
            chosen_font,
            size_pt,
            bold=bold,
            italic=italic,
            color_rgb=color_rgb,
        )


def add_formatted_text(
    paragraph: docx.text.paragraph.Paragraph,
    text: str,
    size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
    color_rgb: RGBColor | None = None,
) -> None:
    """
    Render text into `paragraph`, cleaning inline markdown (`**bold**` and `` `code` ``)
    and applying script-aware fonts for English + Bengali Unicode.
    """
    for token in INLINE_TOKEN_RE.split(text):
        if not token:
            continue
        if token.startswith("**") and token.endswith("**") and len(token) > 4:
            _append_script_aware_runs(
                paragraph,
                token[2:-2],
                size_pt,
                bold=True,
                italic=italic,
                color_rgb=color_rgb,
            )
        elif token.startswith("`") and token.endswith("`") and len(token) > 2:
            _append_script_aware_runs(
                paragraph,
                token[1:-1],
                size_pt,
                bold=bold,
                italic=italic,
                color_rgb=color_rgb,
            )
        else:
            _append_script_aware_runs(
                paragraph,
                token,
                size_pt,
                bold=bold,
                italic=italic,
                color_rgb=color_rgb,
            )


def _style_callout_cell(
    cell: docx.table._Cell,
    *,
    bg_hex: str,
    accent_hex: str,
    border_hex: str,
    width_mm: float = 159.2,
) -> None:
    """Apply background shading, left accent bar, thin borders, and padding to a 1x1 box."""
    cell.width = Mm(width_mm)
    tc_pr = cell._tc.get_or_add_tcPr()

    # Background fill
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), bg_hex)
    tc_pr.append(shd)

    # Borders (thicker left accent bar + subtle outer frame)
    tc_borders = OxmlElement("w:tcBorders")
    border_specs = {
        "left": ("single", "18", accent_hex),
        "top": ("single", "4", border_hex),
        "right": ("single", "4", border_hex),
        "bottom": ("single", "4", border_hex),
    }
    for edge, (val, sz, color) in border_specs.items():
        edge_el = OxmlElement(f"w:{edge}")
        edge_el.set(qn("w:val"), val)
        edge_el.set(qn("w:sz"), sz)
        edge_el.set(qn("w:space"), "0")
        edge_el.set(qn("w:color"), color)
        tc_borders.append(edge_el)
    tc_pr.append(tc_borders)

    # Internal cell padding (in twentieths of a point / dxa: 120 dxa = 6pt, 180 dxa = 9pt)
    tc_mar = OxmlElement("w:tcMar")
    for side, dxa in (("top", "120"), ("bottom", "120"), ("left", "180"), ("right", "160")):
        mar_el = OxmlElement(f"w:{side}")
        mar_el.set(qn("w:w"), dxa)
        mar_el.set(qn("w:type"), "dxa")
        tc_mar.append(mar_el)
    tc_pr.append(tc_mar)


def _add_editorial_box(
    doc: docx.document.Document,
    *,
    title: str,
    items: list[str],
    bg_hex: str,
    accent_hex: str,
    border_hex: str,
    title_color: RGBColor,
) -> None:
    """
    Append a visually separated 1x1 editorial callout box below the publishable story
    so sub-editors can review statistics and verification flags at a glance without
    mixing them into CMS story paragraphs.
    """
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(4)
    spacer.paragraph_format.space_after = Pt(2)

    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False

    cell = table.cell(0, 0)
    _style_callout_cell(
        cell,
        bg_hex=bg_hex,
        accent_hex=accent_hex,
        border_hex=border_hex,
    )

    # Box Header
    hdr_para = cell.paragraphs[0]
    hdr_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hdr_para.paragraph_format.space_before = Pt(0)
    hdr_para.paragraph_format.space_after = Pt(4)
    hdr_para.paragraph_format.line_spacing = 1.15
    hdr_para.paragraph_format.keep_with_next = True
    add_formatted_text(hdr_para, title, 10.5, bold=True, color_rgb=title_color)

    # Bullet Items (bolding short category labels before `:`, e.g. `Missing data:`)
    for idx, item in enumerate(items):
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Mm(4.5)
        p.paragraph_format.first_line_indent = Mm(-4.5)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0 if idx == len(items) - 1 else 3)
        p.paragraph_format.line_spacing = 1.15

        add_formatted_text(p, "•  ", 10.5, bold=True, color_rgb=title_color)

        colon_pos = item.find(":")
        if 0 < colon_pos <= 48:
            label = item[: colon_pos + 1]
            rest = item[colon_pos + 1 :]
            add_formatted_text(p, label, 10.5, bold=True, color_rgb=COLOR_BOX_TEXT)
            add_formatted_text(p, rest, 10.5, bold=False, color_rgb=COLOR_BOX_TEXT)
        else:
            add_formatted_text(p, item, 10.5, bold=False, color_rgb=COLOR_BOX_TEXT)


def build_newsroom_docx(story: EditedStory, *, clean: bool = False) -> docx.document.Document:
    """
    Construct an A4 Newsroom Word document (Times New Roman 12pt body, 16pt bold headline,
    bold dateline, and optional styled Key Statistics & Verification Flags boxes).
    """
    doc = docx.Document()

    # Configure A4 page geometry (210mm x 297mm) with 1-inch (25.4mm) margins
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.top_margin = Mm(25.4)
        section.bottom_margin = Mm(25.4)
        section.left_margin = Mm(25.4)
        section.right_margin = Mm(25.4)

    # Configure default Normal style to Times New Roman 12pt
    normal_style = doc.styles["Normal"]
    normal_style.font.name = LATIN_FONT
    normal_style.font.size = Pt(12)

    # 1. Headline (16pt Bold Times New Roman)
    h_para = doc.add_paragraph()
    h_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h_para.paragraph_format.space_before = Pt(0)
    h_para.paragraph_format.space_after = Pt(3 if story.subhead else 10)
    h_para.paragraph_format.line_spacing = 1.15
    h_para.paragraph_format.keep_with_next = True
    add_formatted_text(h_para, story.headline, 16.0, bold=True)

    # 2. Optional Subhead (13pt Italic Times New Roman)
    if story.subhead:
        sub_para = doc.add_paragraph()
        sub_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        sub_para.paragraph_format.space_before = Pt(0)
        sub_para.paragraph_format.space_after = Pt(10)
        sub_para.paragraph_format.line_spacing = 1.15
        sub_para.paragraph_format.keep_with_next = True
        add_formatted_text(sub_para, story.subhead, 13.0, italic=True, color_rgb=COLOR_SUBHEAD)

    # 3. Story Body Paragraphs (12pt Times New Roman, bolding dateline on first paragraph)
    for idx, para_text in enumerate(story.paragraphs):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.line_spacing = 1.25

        if idx == 0:
            dl_match = DATELINE_RE.match(para_text)
            if dl_match:
                add_formatted_text(p, dl_match.group(1), 12.0, bold=True)
                add_formatted_text(p, dl_match.group(2), 12.0, bold=False)
                continue

        add_formatted_text(p, para_text, 12.0, bold=False)

    # 4. Editorial Metadata Boxes (omitted when `--clean` is requested)
    if not clean:
        if story.statistics:
            _add_editorial_box(
                doc,
                title="KEY STATISTICS",
                items=story.statistics,
                bg_hex="F8FAFC",
                accent_hex="1E3A5F",
                border_hex="CBD5E1",
                title_color=COLOR_STATS_TITLE,
            )

        if story.flags:
            _add_editorial_box(
                doc,
                title="TO CHECK / MISSING DATA & FLAGS",
                items=story.flags,
                bg_hex="FFFBEB",
                accent_hex="D97706",
                border_hex="FCD34D",
                title_color=COLOR_FLAGS_TITLE,
            )

    return doc


# ---------------------------------------------------------------------------
# 7. PUBLIC CONVERSION API (Used by both CLI and `save_prs.py`)
# ---------------------------------------------------------------------------
def convert_single_txt(
    txt_path: Path,
    output_dir: Path = DOCX_DIR,
    *,
    clean: bool = False,
) -> Path:
    """
    Convert a single edited `.txt` file into a formatted `.docx` inside `output_dir`.
    Verifies the written `.docx` file exists and is non-empty before returning its path.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    raw_text = txt_path.read_text(encoding="utf-8")
    if not raw_text.strip():
        raise ValueError("Source .txt file is empty")

    story = parse_edited_txt(raw_text, fallback_title=txt_path.stem)
    doc = build_newsroom_docx(story, clean=clean)

    docx_path = output_dir / f"{txt_path.stem}.docx"
    doc.save(str(docx_path))

    if not docx_path.is_file() or docx_path.stat().st_size == 0:
        raise OSError(f"Verification failed after saving {docx_path.name}")

    return docx_path


def convert_txt_files(
    txt_paths: list[Path],
    output_dir: Path = DOCX_DIR,
    *,
    clean: bool = False,
    force: bool = False,
    log_action: bool = True,
) -> tuple[int, int, list[tuple[str, str]]]:
    """
    Convert a list of `.txt` files to `.docx`.
    Skips files whose `.docx` already exists and is at least as new as `.txt`
    unless `force=True` or `clean=True`.

    Returns `(converted_count, skipped_count, failures[(filename, reason)])`.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    converted_count = 0
    skipped_count = 0
    failures: list[tuple[str, str]] = []

    for txt_path in txt_paths:
        target_docx = output_dir / f"{txt_path.stem}.docx"

        if not force and not clean and target_docx.is_file() and target_docx.stat().st_size > 0:
            if target_docx.stat().st_mtime >= txt_path.stat().st_mtime:
                skipped_count += 1
                continue

        try:
            saved_docx = convert_single_txt(txt_path, output_dir=output_dir, clean=clean)
            converted_count += 1
            if log_action:
                mode_tag = " [clean]" if clean else ""
                try:
                    rel_out = saved_docx.relative_to(PROJECT_ROOT).as_posix()
                except ValueError:
                    rel_out = str(saved_docx)
                write_log("DOCX_OK", txt_path.name, f"{rel_out}{mode_tag}")
        except PermissionError:
            reason = (
                f"Permission denied writing {target_docx.name} "
                "(close the file in Microsoft Word and retry)"
            )
            failures.append((txt_path.name, reason))
            if log_action:
                write_log("DOCX_ERROR", txt_path.name, reason)
        except Exception as exc:
            reason = f"{type(exc).__name__}: {exc}"
            failures.append((txt_path.name, reason))
            if log_action:
                write_log("DOCX_ERROR", txt_path.name, reason)

    return converted_count, skipped_count, failures


def discover_txt_files(input_dir: Path) -> list[Path]:
    """Return sorted `.txt` files directly inside `input_dir`, skipping temp/system files."""
    if not input_dir.is_dir():
        return []
    found: list[Path] = []
    for entry in sorted(input_dir.iterdir(), key=lambda p: p.name.lower()):
        if not entry.is_file():
            continue
        if entry.name.startswith(".") or entry.name.startswith("~$"):
            continue
        if entry.name.lower() in IGNORED_FILENAMES:
            continue
        if entry.suffix.lower() == ".txt":
            found.append(entry)
    return found


# ---------------------------------------------------------------------------
# 8. CLI ENTRY POINT
# ---------------------------------------------------------------------------
def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Convert edited British English .txt files into formatted newsroom .docx files (0 LLM tokens)."
    )
    parser.add_argument(
        "files",
        nargs="*",
        help="Optional specific .txt file(s) to convert. Defaults to all .txt files in edited/.",
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=EDITED_DIR,
        help="Directory containing edited .txt files (default: edited/).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output directory for .docx files (default: <input>/docx, i.e. edited/docx/).",
    )
    parser.add_argument(
        "--clean",
        action="store_true",
        help="Export story-only .docx files (omit <statistics> and TO CHECK / MISSING DATA & FLAGS).",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Regenerate .docx files even when an up-to-date .docx already exists.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    input_dir: Path = args.input.resolve()
    output_dir: Path = (args.output if args.output is not None else (input_dir / "docx")).resolve()

    if args.files:
        candidates: list[Path] = []
        for raw_arg in args.files:
            candidate = Path(raw_arg).resolve()
            if not candidate.is_file():
                print(f"STATUS: FILE_NOT_FOUND ({ascii_safe(raw_arg)})")
                return 1
            candidates.append(candidate)
        force_run = True
    else:
        candidates = discover_txt_files(input_dir)
        force_run = bool(args.force or args.clean)

    if not candidates:
        print("STATUS: NO_TXT_FILES")
        print("No edited .txt files found to convert.")
        return 0

    converted, skipped, failures = convert_txt_files(
        candidates,
        output_dir=output_dir,
        clean=bool(args.clean),
        force=force_run,
        log_action=True,
    )

    try:
        out_label = output_dir.relative_to(PROJECT_ROOT).as_posix() + "/"
    except ValueError:
        out_label = str(output_dir)

    mode_note = " (clean story-only mode)" if args.clean else ""
    if failures:
        print("STATUS: PARTIAL_DOCX_ERROR")
        print(
            f"Converted {converted} file(s), skipped {skipped} up-to-date -> "
            f"{ascii_safe(out_label)}{mode_note}"
        )
        print(f"Failed ({len(failures)}):")
        for fname, reason in failures:
            print(f"  - {ascii_safe(fname)}: {ascii_safe(reason)}")
        return 1

    print("STATUS: DOCX_COMPLETE")
    print(
        f"Converted {converted} .docx file(s) (skipped {skipped} already up-to-date) -> "
        f"{ascii_safe(out_label)}{mode_note}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
