"""
================================================================================
        REPORT FORMATTER — CLEAN ACADEMIC & TECHNICAL DOCUMENT STUDIO
================================================================================
A commercial-grade academic & executive report engineering desktop suite built
with PyQt6 (macOS Cupertino & Google Material 3 design system) and an OpenXML
typesetting engine pairing Pandoc with python-docx.

FLAGSHIP CAPABILITIES:
  • Full-Bleed A4 Canva Cover Page Inserter: Zero-margin Section 1 insertion
    with automatic section break restoring standard margins and page numbering.
  • Dynamic Microsoft Word Table of Contents (TOC) with page breaks.
  • Running Headers & "Page X of Y" Footers with Different First Page.
  • Interactive Canva Cover Card with live in-app thumbnail preview.
  • Document Inspector: live page estimation, Flesch-Kincaid readability,
    word count goal tracker, equation health scanner.
  • Obsidian Callout Cards (> [!NOTE], > [!WARNING], > [!TIP], > [!IMPORTANT]).
  • Smart Table Auto-Styler: auto-proportioned columns, cell padding, zebra rows.
  • Academic Title Banner from YAML frontmatter with hairline dividers.
  • Hierarchical Heading Auto-Numbering (1.0, 1.1, 1.2).
  • Color Palette Presets (Modern Tech, Executive Minimal, Emerald, Burgundy).
  • Native GPU-accelerated Qt rendering with flawless centering on maximize.
================================================================================
"""

import os
import sys
import re
import json
import time
import shutil
import tempfile
import urllib.request
import zipfile
from datetime import datetime
from typing import List, Tuple, Optional, Set, Dict, Any

# PyQt6 Framework
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QSize
from PyQt6.QtGui import QFont, QColor, QPalette, QDragEnterEvent, QDropEvent, QPixmap, QIcon
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QLineEdit, QProgressBar, QStackedWidget,
    QFrame, QFileDialog, QMessageBox, QCheckBox, QScrollArea,
    QButtonGroup, QSizePolicy, QComboBox
)

# OpenXML Document Processing
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
import pypandoc
from PIL import Image


# ==============================================================================
# 1. APPLICATION ENVIRONMENT & PERSISTENCE
# ==============================================================================

def get_base_path() -> str:
    if getattr(sys, "frozen", False):
        return getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def get_app_data_dir() -> str:
    base = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
    path = os.path.join(base, "ReportFormatter")
    os.makedirs(path, exist_ok=True)
    return path


CONFIG_FILE = os.path.join(get_app_data_dir(), "preferences.json")
HISTORY_FILE = os.path.join(get_app_data_dir(), "history.json")


def load_preferences() -> Dict[str, Any]:
    defaults = {
        "smart_callouts": True,
        "beautify_tables": True,
        "smart_math_centering": True,
        "smart_table_booktabs": True,
        "typographic_rhythm": True,
        "list_compression": True,
        "docked_captions": True,
        "code_block_framing": True,
        "h1_page_break": False,
        "clean_blank_lines": True,
        "academic_title_block": True,
        "auto_number_headings": False,
        "insert_toc": False,
        "running_footers": True,
        "strict_latex_guard": True,
        "preset_theme": "Modern Tech (Navy)",
        "theme": "dark",
        "last_template_path": "",
        "target_word_goal": 3000
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                defaults.update(data)
        except Exception:
            pass
    return defaults


def save_preferences(prefs: Dict[str, Any]) -> None:
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(prefs, f, indent=2)
    except Exception:
        pass


def load_history() -> List[Dict[str, Any]]:
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return []


def add_history_entry(entry: Dict[str, Any]) -> None:
    h = load_history()
    h.insert(0, entry)
    h = h[:40]
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(h, f, indent=2)
    except Exception:
        pass


def clear_history() -> None:
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump([], f)
    except Exception:
        pass


# ==============================================================================
# 2. PANDOC ENGINE RESOLUTION
# ==============================================================================

def resolve_or_fetch_pandoc(status_callback=None) -> str:
    candidate_paths = []
    base_dir = get_base_path()

    candidate_paths.append(os.path.join(base_dir, "pandoc.exe"))
    candidate_paths.append(os.path.join(base_dir, "pandoc", "pandoc.exe"))
    candidate_paths.append(os.path.join(base_dir, "pypandoc", "files", "pandoc.exe"))

    exe_dir = os.path.dirname(sys.executable)
    candidate_paths.append(os.path.join(exe_dir, "pandoc.exe"))

    try:
        bundled = pypandoc.get_pandoc_path()
        if bundled:
            candidate_paths.append(bundled if bundled.endswith(".exe") else bundled + ".exe")
            candidate_paths.append(bundled)
    except Exception:
        pass

    sys_pandoc = shutil.which("pandoc")
    if sys_pandoc:
        candidate_paths.append(sys_pandoc)

    appdata_bin = os.path.join(get_app_data_dir(), "bin", "pandoc.exe")
    candidate_paths.append(appdata_bin)

    for path in candidate_paths:
        if path and os.path.exists(path) and os.path.isfile(path):
            os.environ["PYPANDOC_PANDOC"] = path
            return path

    if status_callback:
        status_callback("Downloading typesetting engine (first-run setup)...", 20)

    bin_dir = os.path.join(get_app_data_dir(), "bin")
    os.makedirs(bin_dir, exist_ok=True)
    target_exe = os.path.join(bin_dir, "pandoc.exe")
    download_url = "https://github.com/jgm/pandoc/releases/download/3.1.13/pandoc-3.1.13-windows-x86_64.zip"
    temp_zip = os.path.join(bin_dir, "pandoc_temp.zip")

    try:
        def download_progress(block_num, block_size, total_size):
            if total_size > 0 and status_callback:
                pct = int(min(90, 20 + (block_num * block_size / total_size) * 60))
                status_callback(f"Downloading engine ({pct}%)...", pct)

        urllib.request.urlretrieve(download_url, temp_zip, reporthook=download_progress)
        with zipfile.ZipFile(temp_zip, "r") as zf:
            for member in zf.namelist():
                if member.endswith("pandoc.exe"):
                    with zf.open(member) as src, open(target_exe, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    break
        if os.path.exists(temp_zip):
            os.remove(temp_zip)
        if os.path.exists(target_exe):
            os.environ["PYPANDOC_PANDOC"] = target_exe
            return target_exe
    except Exception as e:
        raise RuntimeError(f"Could not initialize Pandoc engine: {e}")

    raise RuntimeError("Pandoc binary could not be resolved.")


# ==============================================================================
# 3. DOCUMENT INSPECTOR & READABILITY ENGINE
# ==============================================================================

def calculate_readability(text: str) -> Dict[str, Any]:
    """Calculates Flesch-Kincaid grade level and reading ease score."""
    sentences = re.split(r"[.!?]+", text)
    sentences = [s.strip() for s in sentences if len(s.strip()) > 2]
    words = re.findall(r"\b[a-zA-Z]+\b", text)

    num_sentences = max(1, len(sentences))
    num_words = max(1, len(words))

    # Syllable approximation
    def count_syllables(w):
        w = w.lower()
        count = len(re.findall(r"[aeiouy]+", w))
        if w.endswith("e") and not w.endswith("le") and count > 1:
            count -= 1
        return max(1, count)

    total_syllables = sum(count_syllables(w) for w in words)

    # Flesch Reading Ease
    ease = 206.835 - 1.015 * (num_words / num_sentences) - 84.6 * (total_syllables / num_words)
    ease = max(0, min(100, round(ease, 1)))

    # Flesch-Kincaid Grade Level
    grade = 0.39 * (num_words / num_sentences) + 11.8 * (total_syllables / num_words) - 15.59
    grade = max(1, round(grade, 1))

    if ease >= 70:
        level_desc = "Accessible / Conversational"
    elif ease >= 50:
        level_desc = "Standard Technical"
    elif ease >= 30:
        level_desc = "Academic / Research Grade"
    else:
        level_desc = "Advanced Scholarly"

    return {
        "reading_ease": ease,
        "grade_level": grade,
        "level_desc": level_desc
    }


TABLE_BR_SENTINEL = "REPFMTBR001"


def normalize_latex_delimiters(content: str) -> str:
    """
    Normalizes single- and double-escaped LaTeX math delimiters
    (\\[...\\], \\[...\\], \\(...\\), \\(...\\)) to Pandoc $...$ / $$...$$
    delimiters while preserving fenced code blocks and inline code spans.
    """
    lines = content.splitlines(keepends=True)
    out_lines = []
    in_code_block = False

    # First handle line-by-line code fencing, then normalize math across non-code text.
    non_code_buf = []

    def _flush_non_code():
        if not non_code_buf:
            return
        chunk = "".join(non_code_buf)
        non_code_buf.clear()

        # Process inline code spans and math delimiters sequentially so paired
        # \(...\) or \\(...\\) can trim inner whitespace safely.
        pos = 0
        result = []
        math_pair_re = re.compile(
            r"(`+[^`]*?`+)"
            r"|\\\\\[(.*?)\\\\\]"
            r"|(?<!\\)\\\[(.*?)(?<!\\)\\\]"
            r"|\\\\\((.*?)\\\\\)"
            r"|(?<!\\)\\\((.*?)(?<!\\)\\\)",
            flags=re.DOTALL,
        )
        for m in math_pair_re.finditer(chunk):
            if m.start() > pos:
                result.append(chunk[pos:m.start()])
            if m.group(1) is not None:
                result.append(m.group(1))
            elif m.group(2) is not None:
                result.append(f"$${m.group(2).strip()}$$")
            elif m.group(3) is not None:
                result.append(f"$${m.group(3).strip()}$$")
            elif m.group(4) is not None:
                result.append(f"${m.group(4).strip()}$")
            elif m.group(5) is not None:
                result.append(f"${m.group(5).strip()}$")
            pos = m.end()
        if pos < len(chunk):
            result.append(chunk[pos:])
        out_lines.append("".join(result))

    for line in lines:
        stripped = line.strip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            _flush_non_code()
            in_code_block = not in_code_block
            out_lines.append(line)
        elif in_code_block:
            out_lines.append(line)
        else:
            non_code_buf.append(line)

    _flush_non_code()
    return "".join(out_lines)


def analyze_markdown_document(filepath: str) -> Dict[str, Any]:
    if not os.path.exists(filepath):
        return {}

    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()

    lines = content.splitlines()

    frontmatter = {}
    body_lines = lines
    if len(lines) > 0 and lines[0].strip() == "---":
        closing_idx = -1
        for idx in range(1, len(lines)):
            if lines[idx].strip() == "---":
                closing_idx = idx
                break
        if closing_idx != -1:
            raw_yaml = "\n".join(lines[1:closing_idx])
            body_lines = lines[closing_idx + 1:]
            for y_line in raw_yaml.splitlines():
                if ":" in y_line:
                    k, v = y_line.split(":", 1)
                    frontmatter[k.strip()] = v.strip().strip('"').strip("'")

    body_text = "\n".join(body_lines)
    words = re.findall(r"\b\w+\b", body_text)
    word_count = len(words)
    reading_time_min = max(1, round(word_count / 200))
    est_pages = max(1, round(word_count / 420, 1))

    h1_count = len([l for l in body_lines if l.strip().startswith("# ")])
    h2_count = len([l for l in body_lines if l.strip().startswith("## ")])
    h3_count = len([l for l in body_lines if l.strip().startswith("### ")])

    norm_content = normalize_latex_delimiters(content)
    block_equations = re.findall(r"(?<!\\)\$\$.*?(?<!\\)\$\$", norm_content, flags=re.DOTALL)
    block_eq_count = len(block_equations)

    masked = re.sub(r"(?<!\\)\$\$.*?(?<!\\)\$\$", "", norm_content, flags=re.DOTALL)
    inline_equations = re.findall(r"(?<!\\)\$(?!\$).+?(?<!\\)\$(?!\$)", masked)
    inline_eq_count = len(inline_equations)

    table_rows = [l for l in body_lines if l.strip().startswith("|") and l.strip().endswith("|")]
    has_tables = len(table_rows) > 0
    callout_matches = re.findall(r"^\s*>\s*\[!(NOTE|WARNING|TIP|IMPORTANT|CAUTION|INFO|QUOTE)\]", content, flags=re.MULTILINE | re.IGNORECASE)
    callout_count = len(callout_matches)

    latex_issues = validate_latex_equations(norm_content)
    readability = calculate_readability(body_text)

    return {
        "filename": os.path.basename(filepath),
        "filepath": filepath,
        "filesize_kb": round(os.path.getsize(filepath) / 1024, 1),
        "word_count": word_count,
        "est_pages": est_pages,
        "reading_time_min": reading_time_min,
        "line_count": len(lines),
        "h1_count": h1_count,
        "h2_count": h2_count,
        "h3_count": h3_count,
        "inline_eq_count": inline_eq_count,
        "block_eq_count": block_eq_count,
        "total_equations": inline_eq_count + block_eq_count,
        "has_tables": has_tables,
        "callout_count": callout_count,
        "frontmatter": frontmatter,
        "latex_issues": latex_issues,
        "is_latex_healthy": len(latex_issues) == 0,
        "readability": readability
    }


def validate_latex_equations(content: str) -> List[Tuple[int, str, str]]:
    issues = []
    content = normalize_latex_delimiters(content)
    lines = content.splitlines()

    in_block = False
    block_start_line = 0
    block_buffer = []

    for line_idx, line in enumerate(lines, start=1):
        dollars_double = len(re.findall(r"(?<!\\)\$\$", line))
        if dollars_double == 1:
            if not in_block:
                in_block = True
                block_start_line = line_idx
                block_buffer = [line]
            else:
                in_block = False
                block_buffer.append(line)
                eq_str = "\n".join(block_buffer)
                opens = eq_str.count("{") - eq_str.count(r"\{")
                closes = eq_str.count("}") - eq_str.count(r"\}")
                if opens != closes:
                    issues.append((
                        block_start_line,
                        eq_str.strip()[:60] + "...",
                        f"Unbalanced braces ({opens} open vs {closes} close)"
                    ))
                block_buffer = []
        elif dollars_double >= 2:
            matches = re.findall(r"(?<!\\)\$\$(.+?)(?<!\\)\$\$", line)
            for eq in matches:
                opens = eq.count("{") - eq.count(r"\{")
                closes = eq.count("}") - eq.count(r"\}")
                if opens != closes:
                    issues.append((
                        line_idx,
                        f"$${eq.strip()[:50]}$$",
                        f"Unbalanced braces ({opens} open vs {closes} close)"
                    ))

    if in_block:
        issues.append((
            block_start_line,
            "\n".join(block_buffer).strip()[:60],
            "Unclosed block equation ($$ opened without matching $$)"
        ))

    for line_idx, line in enumerate(lines, start=1):
        if line.strip() == "$$":
            continue
        masked = re.sub(r"(?<!\\)\$\$.*?(?<!\\)\$\$", "", line)
        masked = re.sub(r"(?<!\\)\$\$", "", masked)
        single_matches = re.findall(r"(?<!\\)\$(?!\$)(.+?)(?<!\\)\$(?!\$)", masked)
        unclosed_dollar = len(re.findall(r"(?<!\\)\$(?!\$)", masked))
        if unclosed_dollar % 2 != 0:
            issues.append((
                line_idx,
                line.strip()[:60],
                "Possible unclosed inline equation delimiter ($)"
            ))
        for eq in single_matches:
            opens = eq.count("{") - eq.count(r"\{")
            closes = eq.count("}") - eq.count(r"\}")
            if opens != closes:
                issues.append((
                    line_idx,
                    f"${eq.strip()[:40]}$",
                    f"Unbalanced braces in inline math ({opens} open vs {closes} close)"
                ))

    return issues


# ==============================================================================
# 4. SMART TYPESETTING & CANVA A4 COVER ENGINE
# ==============================================================================

CALLOUT_CONFIGS = {
    "NOTE": {"color": "0A84FF", "bg": "F0F6FF", "label": "Note"},
    "INFO": {"color": "0A84FF", "bg": "F0F6FF", "label": "Information"},
    "TIP": {"color": "30D158", "bg": "F0FFF4", "label": "Tip"},
    "IMPORTANT": {"color": "BF5AF2", "bg": "FBF4FF", "label": "Important"},
    "WARNING": {"color": "FF9F0A", "bg": "FFF9F0", "label": "Warning"},
    "CAUTION": {"color": "FF453A", "bg": "FFF2F2", "label": "Caution"},
    "QUOTE": {"color": "8E8E93", "bg": "F5F5F7", "label": "Quote"}
}

THEME_HEADER_COLORS = {
    "Modern Tech (Navy)": {"primary": "003366", "secondary": "1F497D", "tbl_hdr": "003366"},
    "Executive Minimal (Charcoal)": {"primary": "222222", "secondary": "444444", "tbl_hdr": "2A2A2D"},
    "Emerald Corporate": {"primary": "1B4D3E", "secondary": "285F4D", "tbl_hdr": "1B4D3E"},
    "Burgundy Academic": {"primary": "800020", "secondary": "9E1B32", "tbl_hdr": "800020"}
}


def smart_preprocess_markdown(
    content: str,
    available_styles: Set[str],
    options: Dict[str, Any]
) -> Tuple[str, Dict[str, Any]]:
    content = normalize_latex_delimiters(content)
    metadata = {}
    lines = content.splitlines()
    processed_lines = []

    in_frontmatter = False
    frontmatter_lines = []

    for i, line in enumerate(lines):
        if i == 0 and line.strip() == "---":
            in_frontmatter = True
            continue
        if in_frontmatter:
            if line.strip() == "---":
                in_frontmatter = False
                for ym in frontmatter_lines:
                    if ":" in ym:
                        k, v = ym.split(":", 1)
                        metadata[k.strip().lower()] = v.strip().strip('"').strip("'")
            else:
                frontmatter_lines.append(line)
            continue
        processed_lines.append(line)

    h1_count = 0
    h2_count = 0
    h3_count = 0

    h1_missing = "Heading 1" not in available_styles
    h2_missing = "Heading 2" not in available_styles
    h3_missing = "Heading 3" not in available_styles

    do_number = options.get("auto_number_headings", False)
    final_lines = []
    in_code_block = False

    for line in processed_lines:
        stripped = line.strip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_code_block = not in_code_block
            final_lines.append(line)
            continue

        if not in_code_block and re.match(r"^-{3,}\s*$", stripped):
            # Pad horizontal rules with blank lines so Pandoc never mistakes them
            # for YAML metadata, Setext H2 headings, or simple_table borders.
            if final_lines and final_lines[-1].strip() != "":
                final_lines.append("")
            final_lines.append(line)
            final_lines.append("")
            continue

        if not in_code_block and stripped.startswith("# "):
            h1_count += 1
            h2_count = 0
            h3_count = 0
            title = stripped[2:].strip()
            num_prefix = f"{h1_count}. " if do_number else ""
            if h1_missing:
                final_lines.append(f"**{num_prefix}{title}**\n")
            else:
                final_lines.append(f"# {num_prefix}{title}")
        elif stripped.startswith("## "):
            h2_count += 1
            h3_count = 0
            title = stripped[3:].strip()
            num_prefix = f"{h1_count}.{h2_count} " if (do_number and h1_count > 0) else ""
            if h2_missing:
                final_lines.append(f"**{num_prefix}{title}**\n")
            else:
                final_lines.append(f"## {num_prefix}{title}")
        elif stripped.startswith("### "):
            h3_count += 1
            title = stripped[4:].strip()
            num_prefix = f"{h1_count}.{h2_count}.{h3_count} " if (do_number and h1_count > 0 and h2_count > 0) else ""
            if h3_missing:
                final_lines.append(f"**{num_prefix}{title}**\n")
            else:
                final_lines.append(f"### {num_prefix}{title}")
        else:
            if not in_code_block and stripped.startswith("|") and stripped.endswith("|"):
                line = re.sub(r"<br\s*/?>", TABLE_BR_SENTINEL, line, flags=re.IGNORECASE)
            final_lines.append(line)

    return "\n".join(final_lines), metadata


# ==============================================================================
# 4B. SMART TEXTBOOK & EXECUTIVE TYPESETTING INTELLIGENCE MODULES
# ==============================================================================

def beautify_math_equations(doc: docx.Document, spacing_pt: int = 12) -> bool:
    """
    Intelligently formats display equations: centers formulas horizontally, enforces
    Word OMML center justification, sets generous vertical breathing room (10-12pt),
    and prevents inline formula collisions.
    """
    modified = False
    m_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    for p in doc.paragraphs:
        has_omath_para = len(p._p.xpath(".//m:oMathPara")) > 0
        has_omath = len(p._p.xpath(".//m:oMath")) > 0
        is_display_math = has_omath_para or (has_omath and len(p.text.strip()) <= 4)

        if is_display_math:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pPr = p._p.get_or_add_pPr()
            jc = pPr.find(qn("w:jc"))
            if jc is None:
                pPr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="center"/>'))
            else:
                jc.set(qn("w:val"), "center")

            omath_paras = p._p.xpath(".//m:oMathPara")
            for omp in omath_paras:
                pr = omp.find(f"{{{m_ns}}}oMathParaPr")
                if pr is None:
                    pr = parse_xml(f'<m:oMathParaPr xmlns:m="{m_ns}"><m:jc m:val="center"/></m:oMathParaPr>')
                    omp.insert(0, pr)
                else:
                    jc_m = pr.find(f"{{{m_ns}}}jc")
                    if jc_m is None:
                        pr.append(parse_xml(f'<m:jc xmlns:m="{m_ns}" m:val="center"/>'))
                    else:
                        jc_m.set(f"{{{m_ns}}}val", "center")

            p.paragraph_format.space_before = Pt(spacing_pt)
            p.paragraph_format.space_after = Pt(spacing_pt)
            p.paragraph_format.keep_together = True
            modified = True

    return modified


def restore_table_line_breaks(doc: docx.Document) -> bool:
    """Replaces TABLE_BR_SENTINEL inside table cells with native Word <w:br/> line breaks."""
    modified = False
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xml_ns = "http://www.w3.org/XML/1998/namespace"

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r_elem in p._p.xpath(".//w:r"):
                        for t_elem in list(r_elem.findall(f"{{{w_ns}}}t")):
                            text = t_elem.text or ""
                            if TABLE_BR_SENTINEL not in text:
                                continue
                            parts = text.split(TABLE_BR_SENTINEL)
                            idx = list(r_elem).index(t_elem)
                            r_elem.remove(t_elem)
                            insert_at = idx
                            for p_idx, part in enumerate(parts):
                                if p_idx > 0:
                                    br = parse_xml(f'<w:br {nsdecls("w")}/>')
                                    r_elem.insert(insert_at, br)
                                    insert_at += 1
                                new_t = parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve"></w:t>')
                                new_t.text = part
                                r_elem.insert(insert_at, new_t)
                                insert_at += 1
                            modified = True
    return modified


def beautify_tables_booktabs(doc: docx.Document, theme_cfg: Dict[str, str], options: Dict[str, Any]) -> bool:
    """
    Applies high-grade textbook (Booktabs / IEEE / Springer) table aesthetics:
      • Automatic column content-type detection (numbers right-aligned, status centered, text left).
      • Row-split protection (<w:cantSplit/>) so rows never sever across page breaks.
      • Repeating header row (<w:tblHeader/>) across multi-page tables.
      • Refined booktabs horizontal dividers and removal of harsh vertical cage bars.
      • Alternating zebra striping with comfortable cell padding.
    """
    modified = False
    for tbl in doc.tables:
        if len(tbl.rows) <= 1 and len(tbl.columns) <= 1:
            continue  # Skip 1x1 callout cards

        tbl.alignment = docx.enum.table.WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        num_cols = len(tbl.columns)
        num_rows = len(tbl.rows)
        if num_cols == 0 or num_rows == 0:
            continue

        # 1. Content-Aware Column Analysis
        col_alignments = []
        col_lengths = [0] * num_cols
        num_pattern = re.compile(
            r"^[\$€£¥]?\s*[-+]?\d+(?:,\d{3})*(?:\.\d+)?\s*(?:%|ms|s|mm|cm|m|km|g|kg|J|kJ|W|kW|Hz|kHz|MHz|dB)?\s*$",
            re.IGNORECASE
        )

        for c_idx in range(num_cols):
            data_cells = [tbl.cell(r_idx, c_idx).text.strip() for r_idx in range(1, num_rows)]
            non_empty = [t for t in data_cells if t]
            max_len = max(
                [len(ln) for r in range(num_rows) for ln in tbl.cell(r, c_idx).text.splitlines() if ln.strip()]
                or [5]
            )
            col_lengths[c_idx] = max_len

            if not non_empty:
                col_alignments.append(WD_ALIGN_PARAGRAPH.LEFT)
                continue

            num_matches = sum(1 for t in non_empty if num_pattern.match(t))
            ratio = num_matches / len(non_empty)

            if ratio >= 0.5:
                col_alignments.append(WD_ALIGN_PARAGRAPH.RIGHT)
            elif all(len(t) <= 14 for t in non_empty) and len(non_empty) > 0:
                col_alignments.append(WD_ALIGN_PARAGRAPH.CENTER)
            else:
                col_alignments.append(WD_ALIGN_PARAGRAPH.LEFT)

        # 2. Optimal Column Width Distribution (6.5 inches total)
        total_len = max(sum(col_lengths), num_cols * 6)
        available_width = 6.5
        raw_ratios = [max(0.10, col_lengths[c_idx] / total_len) for c_idx in range(num_cols)]
        ratio_sum = sum(raw_ratios) or 1.0
        for c_idx in range(num_cols):
            col_w = Inches(available_width * (raw_ratios[c_idx] / ratio_sum))
            for row in tbl.rows:
                if c_idx < len(row.cells):
                    row.cells[c_idx].width = col_w

        # 3. Booktabs Table Borders (Clean horizontal rules, no vertical cage)
        tblPr = tbl._tbl.tblPr
        existing_borders = tblPr.find(qn("w:tblBorders"))
        if existing_borders is not None:
            tblPr.remove(existing_borders)

        primary_color = theme_cfg.get("primary", "003366")
        booktabs_borders = parse_xml(f'''
            <w:tblBorders {nsdecls("w")}>
                <w:top w:val="single" w:sz="12" w:space="0" w:color="{primary_color}"/>
                <w:bottom w:val="single" w:sz="12" w:space="0" w:color="{primary_color}"/>
                <w:left w:val="none"/>
                <w:right w:val="none"/>
                <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
                <w:insideV w:val="none"/>
            </w:tblBorders>
        ''')
        tblPr.append(booktabs_borders)

        # 4. Header Row Polish
        header_row = tbl.rows[0]
        header_trPr = header_row._tr.get_or_add_trPr()
        if header_trPr.find(qn("w:tblHeader")) is None:
            header_trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
        if header_trPr.find(qn("w:cantSplit")) is None:
            header_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        for c_idx, cell in enumerate(header_row.cells):
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{theme_cfg["tbl_hdr"]}"/>')
            cell._tc.get_or_add_tcPr().append(shd)
            tcMar = parse_xml(f'''
                <w:tcMar {nsdecls("w")}>
                    <w:top w:w="120" w:type="dxa"/>
                    <w:bottom w:w="120" w:type="dxa"/>
                    <w:left w:w="160" w:type="dxa"/>
                    <w:right w:w="160" w:type="dxa"/>
                </w:tcMar>
            ''')
            cell._tc.get_or_add_tcPr().append(tcMar)
            for p in cell.paragraphs:
                p.alignment = col_alignments[c_idx]
                p.paragraph_format.space_before = Pt(4)
                p.paragraph_format.space_after = Pt(4)
                for run in p.runs:
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        # 5. Data Rows
        for r_idx, row in enumerate(tbl.rows[1:], start=1):
            row_trPr = row._tr.get_or_add_trPr()
            if row_trPr.find(qn("w:cantSplit")) is None:
                row_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

            bg_color = "F8FAFC" if r_idx % 2 == 0 else "FFFFFF"
            for c_idx, cell in enumerate(row.cells):
                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_color}"/>')
                cell._tc.get_or_add_tcPr().append(shd)
                tcMar = parse_xml(f'''
                    <w:tcMar {nsdecls("w")}>
                        <w:top w:w="90" w:type="dxa"/>
                        <w:bottom w:w="90" w:type="dxa"/>
                        <w:left w:w="140" w:type="dxa"/>
                        <w:right w:w="140" w:type="dxa"/>
                    </w:tcMar>
                ''')
                cell._tc.get_or_add_tcPr().append(tcMar)
                for p in cell.paragraphs:
                    p.alignment = col_alignments[c_idx]
                    p.paragraph_format.space_before = Pt(2.5)
                    p.paragraph_format.space_after = Pt(2.5)

        modified = True

    return modified


def apply_typographic_rhythm(doc: docx.Document, options: Dict[str, Any]) -> bool:
    """
    Enforces textbook typographic rhythm across all sections:
      • Strict Heading Orphan Shield (<w:keepNext/>) so headings never sit stranded at page bottom.
      • Heading vertical whitespace harmony (H1: 22pt/8pt, H2: 16pt/6pt, H3: 12pt/4pt).
      • List item compression (tight 2pt between items, 6pt exit spacing after list block).
      • Widow & orphan control (<w:widowControl/>) on all body paragraphs.
      • Removal of redundant consecutive blank lines.
    """
    modified = False
    h1_break = options.get("h1_page_break", False)
    num_paras = len(doc.paragraphs)

    for idx, p in enumerate(doc.paragraphs):
        style_name = p.style.name if p.style else ""
        pPr = p._p.get_or_add_pPr()

        # 1. Enforce Widow & Orphan Control
        if pPr.find(qn("w:widowControl")) is None:
            pPr.append(parse_xml(f'<w:widowControl {nsdecls("w")}/>'))

        # 2. Headings: Strict Orphan Shield (keep_with_next)
        if style_name.startswith("Heading"):
            p.paragraph_format.keep_with_next = True
            if style_name == "Heading 1":
                p.paragraph_format.space_before = Pt(22)
                p.paragraph_format.space_after = Pt(8)
                if h1_break and idx > 0:
                    p.paragraph_format.page_break_before = True
            elif style_name == "Heading 2":
                p.paragraph_format.space_before = Pt(16)
                p.paragraph_format.space_after = Pt(6)
            elif style_name == "Heading 3":
                p.paragraph_format.space_before = Pt(12)
                p.paragraph_format.space_after = Pt(4)
            elif style_name == "Heading 4":
                p.paragraph_format.space_before = Pt(10)
                p.paragraph_format.space_after = Pt(3)
            modified = True
            continue

        # 3. Lists: Compression & Group Rhythm
        is_list = "List" in style_name or pPr.find(qn("w:numPr")) is not None
        if is_list:
            next_is_list = False
            if idx + 1 < num_paras:
                next_p = doc.paragraphs[idx + 1]
                next_style = next_p.style.name if next_p.style else ""
                next_is_list = "List" in next_style or (
                    next_p._p.pPr is not None and next_p._p.pPr.find(qn("w:numPr")) is not None
                )

            p.paragraph_format.space_before = Pt(0)
            if next_is_list:
                p.paragraph_format.space_after = Pt(2)
            else:
                p.paragraph_format.space_after = Pt(6)
            modified = True
            continue

        # 4. Body Paragraphs: Consistent vertical rhythm
        if style_name in ("Normal", "Body Text", "First Paragraph"):
            is_math_display = len(p._p.xpath(".//m:oMathPara")) > 0 or (
                len(p._p.xpath(".//m:oMath")) > 0 and len(p.text.strip()) <= 4
            )
            if not is_math_display:
                if not p.paragraph_format.space_after or p.paragraph_format.space_after.pt < 4:
                    p.paragraph_format.space_after = Pt(5)
                p.paragraph_format.line_spacing = 1.18

    # 5. Collapse Consecutive Blank Paragraphs
    if options.get("clean_blank_lines", True):
        blank_run = []
        for p in list(doc.paragraphs):
            has_media = len(p._p.xpath(".//w:drawing | .//w:pict | .//m:oMath")) > 0
            is_empty = (not has_media) and len(p.text.strip()) == 0
            if is_empty:
                blank_run.append(p)
            else:
                if len(blank_run) > 1:
                    for bp in blank_run[1:]:
                        try:
                            bp._p.getparent().remove(bp._p)
                            modified = True
                        except Exception:
                            pass
                blank_run = []
        if len(blank_run) > 1:
            for bp in blank_run[1:]:
                try:
                    bp._p.getparent().remove(bp._p)
                    modified = True
                except Exception:
                    pass

    return modified


def dock_figures_and_captions(doc: docx.Document) -> bool:
    """
    Horizontally centers figures/charts and locks captions to parent images via
    keep_with_next so figures and explanatory text never separate across page splits.
    """
    modified = False
    num_paras = len(doc.paragraphs)
    for idx, p in enumerate(doc.paragraphs):
        has_drawing = len(p._p.xpath(".//w:drawing | .//w:pict")) > 0
        if has_drawing:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)

            if idx + 1 < num_paras:
                next_p = doc.paragraphs[idx + 1]
                t = next_p.text.strip()
                is_caption = (
                    (next_p.style and "Caption" in next_p.style.name) or
                    t.lower().startswith(("figure", "fig.", "chart", "table", "graph", "diagram")) or
                    (0 < len(t) < 120 and (next_p.runs and next_p.runs[0].italic))
                )
                if is_caption:
                    p.paragraph_format.keep_with_next = True
                    next_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    next_p.paragraph_format.space_before = Pt(3)
                    next_p.paragraph_format.space_after = Pt(14)
                    for r in next_p.runs:
                        r.font.size = Pt(9.5)
                        r.font.italic = True
                        r.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
                    modified = True
    return modified


def format_code_blocks(doc: docx.Document) -> bool:
    """
    Frames source code blocks with soft slate background tinting (#F8FAFC), a 2pt
    left accent line, Consolas 9.5pt typography, and page-split prevention (keep_together).
    """
    modified = False
    for p in doc.paragraphs:
        style_name = p.style.name if p.style else ""
        is_code = (
            style_name in ("Source Code", "Preformatted Text") or
            (p.runs and p.runs[0].font.name in ("Consolas", "Courier New", "Menlo", "Courier"))
        )
        if is_code:
            p.paragraph_format.keep_together = True
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            pPr = p._p.get_or_add_pPr()
            shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
            pPr.append(shd)
            pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="18" w:space="8" w:color="94A3B8"/></w:pBdr>')
            pPr.append(pBdr)
            modified = True
    return modified


def smart_postprocess_docx(
    docx_path: str,
    available_styles: Set[str],
    metadata: Dict[str, Any],
    options: Dict[str, Any],
    cover_image_path: Optional[str] = None
) -> None:
    doc = docx.Document(docx_path)
    modified = False

    theme_cfg = THEME_HEADER_COLORS.get(options.get("preset_theme", "Modern Tech (Navy)"), THEME_HEADER_COLORS["Modern Tech (Navy)"])

    # ---------------- 1. Full-Bleed Edge-to-Edge A4 Canva Cover Page ----------------
    if cover_image_path and os.path.exists(cover_image_path):
        first_p = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
        cover_p = first_p.insert_paragraph_before()
        cover_p.paragraph_format.space_before = Pt(0)
        cover_p.paragraph_format.space_after = Pt(0)
        cover_p.paragraph_format.line_spacing = 1

        run = cover_p.add_run()
        # A4 paper size: 8.27 in x 11.69 in (210mm x 297mm)
        run.add_picture(cover_image_path, width=Inches(8.27), height=Inches(11.69))

        # Attach zero-margin section break to Section 1 (the cover page)
        # 11906 dxa = 8.27 in, 16838 dxa = 11.69 in
        sectPr_xml = f'''
        <w:sectPr {nsdecls("w")}>
            <w:pgSz w:w="11906" w:h="16838"/>
            <w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>
            <w:type w:val="nextPage"/>
        </w:sectPr>
        '''
        cover_p._p.get_or_add_pPr().append(parse_xml(sectPr_xml))
        modified = True

    # ---------------- 2. Native Table of Contents (TOC) Inserter ----------------
    if options.get("insert_toc", False):
        first_content_p = doc.paragraphs[1] if (cover_image_path and len(doc.paragraphs) > 1) else doc.paragraphs[0]

        toc_header_p = first_content_p.insert_paragraph_before()
        toc_header_p.paragraph_format.space_before = Pt(14)
        toc_header_p.paragraph_format.space_after = Pt(8)
        t_run = toc_header_p.add_run("Table of Contents")
        t_run.font.name = "Calibri Light"
        t_run.font.size = Pt(16)
        t_run.bold = True
        r = int(theme_cfg["primary"][0:2], 16)
        g = int(theme_cfg["primary"][2:4], 16)
        b = int(theme_cfg["primary"][4:6], 16)
        t_run.font.color.rgb = RGBColor(r, g, b)

        toc_field_p = first_content_p.insert_paragraph_before()
        toc_field_p._p.append(parse_xml(f'''
            <w:p {nsdecls("w")}>
                <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:fldChar w:fldCharType="end"/></w:r>
            </w:p>
        '''))

        doc.add_page_break()
        modified = True

    # ---------------- 3. Running Footers ("Page X of Y") ----------------
    if options.get("running_footers", True) and doc.sections:
        body_section = doc.sections[1] if (cover_image_path and len(doc.sections) > 1) else doc.sections[0]
        body_section.footer.is_linked_to_previous = False

        footer_p = body_section.footer.paragraphs[0]
        footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        footer_p._p.append(parse_xml(f'''
            <w:p {nsdecls("w")}>
                <w:pPr><w:jc w:val="right"/></w:pPr>
                <w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="18"/><w:color w:val="8E8E93"/></w:rPr><w:t>Page </w:t></w:r>
                <w:fldSimple w:instr="PAGE"/>
                <w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="18"/><w:color w:val="8E8E93"/></w:rPr><w:t> of </w:t></w:r>
                <w:fldSimple w:instr="NUMPAGES"/>
            </w:p>
        '''))
        modified = True

    # ---------------- 4. Academic Title Banner ----------------
    if options.get("academic_title_block", True) and ("title" in metadata or "author" in metadata):
        if not cover_image_path:
            title_text = metadata.get("title", "")
            author_text = metadata.get("author", "")
            date_text = metadata.get("date", datetime.now().strftime("%B %d, %Y"))
            institution = metadata.get("institution", "")

            if title_text:
                first_p = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()
                title_p = first_p.insert_paragraph_before()
                title_p.paragraph_format.space_before = Pt(18)
                title_p.paragraph_format.space_after = Pt(6)
                run = title_p.add_run(title_text)
                run.font.name = "Calibri Light"
                run.font.size = Pt(22)
                run.font.bold = True
                r = int(theme_cfg["primary"][0:2], 16)
                g = int(theme_cfg["primary"][2:4], 16)
                b = int(theme_cfg["primary"][4:6], 16)
                run.font.color.rgb = RGBColor(r, g, b)

                byline_parts = [p for p in [author_text, institution, date_text] if p]
                if byline_parts:
                    byline_p = first_p.insert_paragraph_before()
                    byline_p.paragraph_format.space_after = Pt(14)
                    by_run = byline_p.add_run("  •  ".join(byline_parts))
                    by_run.font.name = "Calibri"
                    by_run.font.size = Pt(10.5)
                    by_run.font.color.rgb = RGBColor(0x63, 0x63, 0x66)

                div_p = first_p.insert_paragraph_before()
                div_p.paragraph_format.space_after = Pt(18)
                pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="4" w:color="D1D1D6"/></w:pBdr>')
                div_p._p.get_or_add_pPr().append(pBdr)
                modified = True

    # ---------------- 5. Obsidian Callouts Transformation ----------------
    if options.get("smart_callouts", True):
        for p in list(doc.paragraphs):
            text = p.text.strip()
            match = re.match(r"^\[!(NOTE|WARNING|TIP|IMPORTANT|CAUTION|INFO|QUOTE)\]\s*(.*)", text, re.IGNORECASE)
            if match:
                ctype = match.group(1).upper()
                ctitle = match.group(2).strip()
                cfg = CALLOUT_CONFIGS.get(ctype, CALLOUT_CONFIGS["NOTE"])

                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = docx.enum.table.WD_TABLE_ALIGNMENT.CENTER
                tbl.autofit = False

                cell = tbl.cell(0, 0)
                cell.width = Inches(6.5)

                shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{cfg["bg"]}"/>')
                cell._tc.get_or_add_tcPr().append(shd)

                borders = parse_xml(f'''
                    <w:tcBorders {nsdecls("w")}>
                        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                        <w:left w:val="single" w:sz="36" w:space="12" w:color="{cfg["color"]}"/>
                        <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                    </w:tcBorders>
                ''')
                cell._tc.get_or_add_tcPr().append(borders)

                tcMar = parse_xml(f'''
                    <w:tcMar {nsdecls("w")}>
                        <w:top w:w="140" w:type="dxa"/>
                        <w:bottom w:w="140" w:type="dxa"/>
                        <w:left w:w="200" w:type="dxa"/>
                        <w:right w:w="200" w:type="dxa"/>
                    </w:tcMar>
                ''')
                cell._tc.get_or_add_tcPr().append(tcMar)

                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(4)
                cp.paragraph_format.space_after = Pt(4)

                badge_run = cp.add_run(f"{cfg['label']}" + (f": {ctitle}" if ctitle else ""))
                badge_run.font.name = "Calibri"
                badge_run.font.bold = True
                badge_run.font.size = Pt(11)
                cr = int(cfg["color"][0:2], 16)
                cg = int(cfg["color"][2:4], 16)
                cb = int(cfg["color"][4:6], 16)
                badge_run.font.color.rgb = RGBColor(cr, cg, cb)

                p._p.addnext(tbl._tbl)
                p._p.getparent().remove(p._p)
                modified = True

    # ---------------- 5B. Restore Soft Line Breaks (<br>) in Tables ----------------
    if restore_table_line_breaks(doc):
        modified = True

    # ---------------- 6. Booktabs Academic Tables & Content-Aware Alignment ----------------
    if options.get("beautify_tables", True) or options.get("smart_table_booktabs", True):
        tbl_mod = beautify_tables_booktabs(doc, theme_cfg, options)
        if tbl_mod:
            modified = True

    # ---------------- 7. Mathematical Typography & Equation Breathers ----------------
    if options.get("smart_math_centering", True):
        math_mod = beautify_math_equations(doc, spacing_pt=12)
        if math_mod:
            modified = True

    # ---------------- 8. Typographic Rhythm & Heading Orphan Shield ----------------
    if options.get("typographic_rhythm", True):
        rhythm_mod = apply_typographic_rhythm(doc, options)
        if rhythm_mod:
            modified = True

    # ---------------- 9. Centered Figures & Docked Captions ----------------
    if options.get("docked_captions", True):
        fig_mod = dock_figures_and_captions(doc)
        if fig_mod:
            modified = True

    # ---------------- 10. Code Block Framing & Page-Split Prevention ----------------
    if options.get("code_block_framing", True):
        code_mod = format_code_blocks(doc)
        if code_mod:
            modified = True

    # ---------------- 11. Fallback Guard ----------------
    for p in doc.paragraphs:
        if p.style and p.style.name not in available_styles and p.style.name != "Normal":
            try:
                p.style = doc.styles["Normal"]
                modified = True
            except Exception:
                pass

    if modified:
        doc.save(docx_path)


# ==============================================================================
# 5. CORE WORKFLOW PIPELINE & ASYNC WORKER THREAD
# ==============================================================================

def execute_typesetting_pipeline(
    source_md: str,
    template_docx: str,
    output_docx: Optional[str] = None,
    options: Optional[Dict[str, Any]] = None,
    cover_image_path: Optional[str] = None,
    progress_callback=None
) -> str:
    if not options:
        options = load_preferences()

    if not os.path.exists(source_md):
        raise FileNotFoundError(f"Source file not found: {source_md}")
    if not os.path.exists(template_docx):
        raise FileNotFoundError(f"Master template not found: {template_docx}")

    if not output_docx:
        s_dir = os.path.dirname(os.path.abspath(source_md))
        s_stem = os.path.splitext(os.path.basename(source_md))[0]
        output_docx = os.path.join(s_dir, f"{s_stem}_Polished.docx")

    if os.path.exists(output_docx):
        try:
            with open(output_docx, "a+b"):
                pass
        except (PermissionError, IOError):
            raise PermissionError(
                f"The target file '{os.path.basename(output_docx)}' is currently open.\n"
                "Please close the Word document before generating."
            )

    if progress_callback:
        progress_callback("Locating typesetting engine...", 15)
    resolve_or_fetch_pandoc()

    if progress_callback:
        progress_callback("Inspecting master template...", 30)
    t_doc = docx.Document(template_docx)
    available_styles = {s.name for s in t_doc.styles}

    if progress_callback:
        progress_callback("Validating Markdown & LaTeX math...", 45)
    with open(source_md, "r", encoding="utf-8", errors="replace") as f:
        raw_md = f.read()

    clean_md, metadata = smart_preprocess_markdown(raw_md, available_styles, options)

    temp_dir = tempfile.mkdtemp(prefix="repfmt_")
    temp_md = os.path.join(temp_dir, "input.md")

    try:
        with open(temp_md, "w", encoding="utf-8") as f:
            f.write(clean_md)

        if progress_callback:
            progress_callback("Compiling Word document & native equations...", 70)

        extra_args = [
            f"--reference-doc={os.path.abspath(template_docx)}",
            "--from=markdown+pipe_tables-yaml_metadata_block+tex_math_dollars",
            "--to=docx",
            "--standalone"
        ]

        pypandoc.convert_file(
            temp_md,
            "docx",
            outputfile=output_docx,
            extra_args=extra_args
        )

        if progress_callback:
            progress_callback("Applying smart formatting & Canva cover...", 88)

        smart_postprocess_docx(
            output_docx,
            available_styles,
            metadata,
            options,
            cover_image_path=cover_image_path
        )

        entry = {
            "title": metadata.get("title", os.path.basename(source_md)),
            "source_path": source_md,
            "output_path": output_docx,
            "has_cover": bool(cover_image_path),
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "file_size_kb": round(os.path.getsize(output_docx) / 1024, 1)
        }
        add_history_entry(entry)

        if progress_callback:
            progress_callback("Complete!", 100)

        return output_docx

    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


class CompilationWorker(QThread):
    progress = pyqtSignal(str, int)
    finished = pyqtSignal(str)
    error = pyqtSignal(str)
    locked_error = pyqtSignal()

    def __init__(self, source_md: str, template_docx: str, output_docx: str, options: Dict[str, Any], cover_image: Optional[str] = None):
        super().__init__()
        self.source_md = source_md
        self.template_docx = template_docx
        self.output_docx = output_docx
        self.options = options
        self.cover_image = cover_image

    def run(self):
        try:
            res = execute_typesetting_pipeline(
                source_md=self.source_md,
                template_docx=self.template_docx,
                output_docx=self.output_docx,
                options=self.options,
                cover_image_path=self.cover_image,
                progress_callback=lambda msg, val: self.progress.emit(msg, val)
            )
            self.finished.emit(res)
        except PermissionError:
            self.locked_error.emit()
        except Exception as e:
            self.error.emit(str(e))


# ==============================================================================
# 6. INTERACTIVE CANVA COVER DROP ZONE WITH LIVE THUMBNAIL
# ==============================================================================

class CanvaCoverDropCard(QFrame):
    coverDropped = pyqtSignal(str)
    coverCleared = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.allowed_exts = [".png", ".jpg", ".jpeg", ".webp"]
        self.current_cover_path = None
        self.setObjectName("DropCard")

        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(14)

        # Left: Live Thumbnail Container
        self.thumb_lbl = QLabel()
        self.thumb_lbl.setFixedSize(54, 76)
        self.thumb_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.thumb_lbl.setObjectName("CoverThumbnail")
        self.thumb_lbl.setText("A4\nCOVER")
        layout.addWidget(self.thumb_lbl)

        # Center: Info & Path Box
        center_box = QVBoxLayout()
        center_box.setSpacing(4)

        h_row = QHBoxLayout()
        self.title_lbl = QLabel("A4 CANVA COVER PAGE [OPTIONAL]")
        self.title_lbl.setObjectName("CardTitle")
        h_row.addWidget(self.title_lbl)

        self.status_badge = QLabel("None")
        self.status_badge.setObjectName("CardBadge")
        h_row.addWidget(self.status_badge, alignment=Qt.AlignmentFlag.AlignRight)
        center_box.addLayout(h_row)

        self.desc_lbl = QLabel("Drop an A4 portrait cover designed in Canva. Injected full-bleed with zero margins.")
        self.desc_lbl.setObjectName("CardSubtitle")
        center_box.addWidget(self.desc_lbl)

        # Path input row
        input_row = QHBoxLayout()
        input_row.setSpacing(8)
        self.path_entry = QLineEdit()
        self.path_entry.setObjectName("PathEntry")
        self.path_entry.setPlaceholderText("Drag & drop Canva A4 export (.png/.jpg) here...")
        input_row.addWidget(self.path_entry)

        self.browse_btn = QPushButton("Browse")
        self.browse_btn.setObjectName("SecondaryButton")
        self.browse_btn.setFixedWidth(80)
        input_row.addWidget(self.browse_btn)

        self.clear_btn = QPushButton("Remove")
        self.clear_btn.setObjectName("SecondaryButton")
        self.clear_btn.setStyleSheet("color: #FF453A;")
        self.clear_btn.setFixedWidth(70)
        self.clear_btn.hide()
        input_row.addWidget(self.clear_btn)

        center_box.addLayout(input_row)
        layout.addLayout(center_box)

        # Events
        self.clear_btn.clicked.connect(self.clear_cover)

    def set_cover(self, path: str):
        if not path or not os.path.exists(path):
            self.clear_cover()
            return

        self.current_cover_path = path
        self.path_entry.setText(path)
        self.clear_btn.show()

        try:
            with Image.open(path) as img:
                w, h = img.size
                ratio = h / max(1, w)
                is_a4 = (1.35 <= ratio <= 1.48)
                self.status_badge.setText("A4 Full-Bleed" if is_a4 else f"{w}x{h}")
                self.status_badge.setStyleSheet("color: #30D158; background-color: #16281B;")

            pixmap = QPixmap(path).scaled(54, 76, Qt.AspectRatioMode.KeepAspectRatioByExpanding, Qt.TransformationMode.SmoothTransformation)
            self.thumb_lbl.setPixmap(pixmap)
            self.coverDropped.emit(path)
        except Exception:
            self.status_badge.setText("Loaded")

    def clear_cover(self):
        self.current_cover_path = None
        self.path_entry.clear()
        self.thumb_lbl.clear()
        self.thumb_lbl.setText("A4\nCOVER")
        self.status_badge.setText("None")
        self.status_badge.setStyleSheet("color: #636366; background-color: #242426;")
        self.clear_btn.hide()
        self.coverCleared.emit()

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls:
                p = urls[0].toLocalFile()
                ext = os.path.splitext(p)[1].lower()
                if ext in self.allowed_exts:
                    event.acceptProposedAction()
                    self.setProperty("dragActive", True)
                    self.style().unpolish(self)
                    self.style().polish(self)
                    return
        event.ignore()

    def dragLeaveEvent(self, event):
        self.setProperty("dragActive", False)
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, event: QDropEvent):
        self.setProperty("dragActive", False)
        self.style().unpolish(self)
        self.style().polish(self)
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            self.set_cover(path)


# ==============================================================================
# 7. MODERN STANDARD DROP ZONE CARD
# ==============================================================================

class DropZoneCard(QFrame):
    fileDropped = pyqtSignal(str)

    def __init__(self, title: str, subtitle: str, allowed_exts: List[str], parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.allowed_exts = [e.lower() for e in allowed_exts]
        self.setObjectName("DropCard")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 14, 18, 14)
        layout.setSpacing(6)

        h_row = QHBoxLayout()
        self.title_lbl = QLabel(title)
        self.title_lbl.setObjectName("CardTitle")
        h_row.addWidget(self.title_lbl)

        self.badge_lbl = QLabel("Ready")
        self.badge_lbl.setObjectName("CardBadge")
        h_row.addWidget(self.badge_lbl, alignment=Qt.AlignmentFlag.AlignRight)
        layout.addLayout(h_row)

        self.sub_lbl = QLabel(subtitle)
        self.sub_lbl.setObjectName("CardSubtitle")
        self.sub_lbl.setWordWrap(True)
        layout.addWidget(self.sub_lbl)

        input_row = QHBoxLayout()
        input_row.setSpacing(8)

        self.path_entry = QLineEdit()
        self.path_entry.setObjectName("PathEntry")
        self.path_entry.setPlaceholderText(f"Drag & drop {', '.join(allowed_exts)} file here or click Browse...")
        input_row.addWidget(self.path_entry)

        self.browse_btn = QPushButton("Browse")
        self.browse_btn.setObjectName("SecondaryButton")
        self.browse_btn.setFixedWidth(84)
        input_row.addWidget(self.browse_btn)

        layout.addLayout(input_row)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls:
                p = urls[0].toLocalFile()
                ext = os.path.splitext(p)[1].lower()
                if ext in self.allowed_exts:
                    event.acceptProposedAction()
                    self.setProperty("dragActive", True)
                    self.style().unpolish(self)
                    self.style().polish(self)
                    return
        event.ignore()

    def dragLeaveEvent(self, event):
        self.setProperty("dragActive", False)
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, event: QDropEvent):
        self.setProperty("dragActive", False)
        self.style().unpolish(self)
        self.style().polish(self)
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            self.path_entry.setText(path)
            self.fileDropped.emit(path)


# ==============================================================================
# 8. MODERN DESIGN SYSTEM (QSS STYLESHEETS)
# ==============================================================================

DARK_STYLESHEET = """
* {
    font-family: 'Segoe UI Variable Text', 'Segoe UI', -apple-system, 'SF Pro Text', sans-serif;
}

QMainWindow, QWidget#CentralWidget, QWidget#StageContainer {
    background-color: #0B0C0E;
    color: #F4F4F5;
}

QLabel#AppTitle {
    color: #FAFAFA;
    font-size: 22px;
    font-weight: 700;
    letter-spacing: -0.3px;
}

QLabel#AppTagline {
    color: #9CA3AF;
    font-size: 12px;
}

QLabel#ProPill {
    background-color: rgba(59, 130, 246, 0.18);
    color: #60A5FA;
    border: 1px solid rgba(59, 130, 246, 0.35);
    font-size: 10px;
    font-weight: 700;
    border-radius: 6px;
    padding: 2px 8px;
}

/* Segmented Navigation */
QFrame#NavSegmented {
    background-color: #14161A;
    border: 1px solid #23262F;
    border-radius: 12px;
    padding: 3px;
}

QPushButton#NavButton {
    background-color: transparent;
    color: #9CA3AF;
    font-size: 12px;
    font-weight: 600;
    border: none;
    border-radius: 9px;
    padding: 7px 16px;
    min-height: 22px;
}

QPushButton#NavButton:hover {
    color: #F4F4F5;
    background-color: #1E2128;
}

QPushButton#NavButton:checked {
    background-color: #252932;
    color: #60A5FA;
    font-weight: 700;
}

/* Drop Cards */
QFrame#DropCard {
    background-color: #14161A;
    border: 1px solid #23262F;
    border-radius: 14px;
}

QFrame#DropCard[dragActive="true"] {
    border: 2px dashed #3B82F6;
    background-color: #131D2E;
}

QLabel#CardTitle {
    color: #60A5FA;
    font-size: 11px;
    font-weight: 700;
    letter-spacing: 0.6px;
}

QLabel#CardSubtitle {
    color: #9CA3AF;
    font-size: 12px;
}

QLabel#StatusLabel {
    color: #F4F4F5;
    font-size: 12px;
    font-weight: 600;
}

QLabel#CardBadge {
    color: #9CA3AF;
    font-size: 10px;
    font-weight: 600;
    background-color: #1E2128;
    border: 1px solid #2A2E39;
    border-radius: 6px;
    padding: 3px 8px;
}

QLabel#CoverThumbnail {
    background-color: #1B1E24;
    border: 1px dashed #323744;
    border-radius: 8px;
    color: #9CA3AF;
    font-size: 10px;
    font-weight: 600;
}

/* Inputs */
QLineEdit#PathEntry {
    background-color: #0F1115;
    color: #F4F4F5;
    border: 1px solid #23262F;
    border-radius: 8px;
    padding: 8px 12px;
    font-size: 12px;
}

QLineEdit#PathEntry:focus {
    border: 1px solid #3B82F6;
    background-color: #0B0C0E;
}

QComboBox {
    background-color: #14161A;
    color: #F4F4F5;
    border: 1px solid #23262F;
    border-radius: 8px;
    padding: 7px 12px;
    font-size: 12px;
}

QComboBox:hover {
    border-color: #323744;
}

QComboBox::drop-down {
    border: none;
    width: 24px;
}

QComboBox QAbstractItemView {
    background-color: #14161A;
    color: #F4F4F5;
    border: 1px solid #23262F;
    selection-background-color: #252932;
    selection-color: #60A5FA;
    outline: none;
}

/* Buttons */
QPushButton#SecondaryButton {
    background-color: #1E2128;
    color: #E4E4E7;
    border: 1px solid #2D323E;
    border-radius: 8px;
    padding: 8px 14px;
    font-size: 12px;
    font-weight: 600;
}

QPushButton#SecondaryButton:hover {
    background-color: #262A33;
    border-color: #3B4150;
}

QPushButton#SecondaryButton:pressed {
    background-color: #181B20;
}

QPushButton#PrimaryButton {
    background-color: #3B82F6;
    color: #FFFFFF;
    border: none;
    border-radius: 10px;
    padding: 12px 24px;
    font-size: 13px;
    font-weight: 700;
}

QPushButton#PrimaryButton:hover {
    background-color: #2563EB;
}

QPushButton#PrimaryButton:pressed {
    background-color: #1D4ED8;
}

QPushButton#PrimaryButton:disabled {
    background-color: #1E2128;
    color: #52525B;
}

QPushButton#SuccessButton {
    background-color: #10B981;
    color: #FFFFFF;
    border: none;
    border-radius: 8px;
    padding: 10px 18px;
    font-size: 12px;
    font-weight: 700;
}

QPushButton#SuccessButton:hover {
    background-color: #059669;
}

/* Progress & Ribbon */
QProgressBar {
    background-color: #1E2128;
    border: none;
    border-radius: 3px;
    height: 6px;
    text-align: center;
}

QProgressBar::chunk {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #3B82F6, stop:1 #10B981);
    border-radius: 3px;
}

QFrame#StatsRibbon {
    background-color: #111317;
    border: 1px solid #23262F;
    border-radius: 10px;
    padding: 8px 14px;
}

QLabel#StatsText {
    color: #9CA3AF;
    font-size: 11px;
}

QFrame#ContentCard {
    background-color: #14161A;
    border: 1px solid #23262F;
    border-radius: 14px;
}

QScrollArea {
    border: none;
    background-color: transparent;
}

QScrollBar:vertical {
    background: transparent;
    width: 7px;
    margin: 2px;
}

QScrollBar::handle:vertical {
    background: #2D323E;
    border-radius: 3px;
    min-height: 24px;
}

QScrollBar::handle:vertical:hover {
    background: #3F4656;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}

QCheckBox {
    color: #F4F4F5;
    font-size: 13px;
    font-weight: 600;
    spacing: 10px;
}

QCheckBox::indicator {
    width: 18px;
    height: 18px;
    border-radius: 5px;
    border: 1px solid #323744;
    background: #0F1115;
}

QCheckBox::indicator:checked {
    background-color: #3B82F6;
    border-color: #3B82F6;
}
"""

LIGHT_STYLESHEET = """
* {
    font-family: 'Segoe UI Variable Text', 'Segoe UI', -apple-system, 'SF Pro Text', sans-serif;
}

QMainWindow, QWidget#CentralWidget, QWidget#StageContainer {
    background-color: #F7F8FA;
    color: #111827;
}

QLabel#AppTitle {
    color: #111827;
    font-size: 22px;
    font-weight: 700;
    letter-spacing: -0.3px;
}

QLabel#AppTagline {
    color: #6B7280;
    font-size: 12px;
}

QLabel#ProPill {
    background-color: #EFF6FF;
    color: #2563EB;
    border: 1px solid #BFDBFE;
    font-size: 10px;
    font-weight: 700;
    border-radius: 6px;
    padding: 2px 8px;
}

QFrame#NavSegmented {
    background-color: #EBEDF0;
    border: 1px solid #E5E7EB;
    border-radius: 12px;
    padding: 3px;
}

QPushButton#NavButton {
    background-color: transparent;
    color: #6B7280;
    font-size: 12px;
    font-weight: 600;
    border: none;
    border-radius: 9px;
    padding: 7px 16px;
    min-height: 22px;
}

QPushButton#NavButton:hover {
    color: #111827;
    background-color: #E2E4E9;
}

QPushButton#NavButton:checked {
    background-color: #FFFFFF;
    color: #2563EB;
    font-weight: 700;
}

QFrame#DropCard {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    border-radius: 14px;
}

QFrame#DropCard[dragActive="true"] {
    border: 2px dashed #2563EB;
    background-color: #EFF6FF;
}

QLabel#CardTitle {
    color: #2563EB;
    font-size: 11px;
    font-weight: 700;
    letter-spacing: 0.6px;
}

QLabel#CardSubtitle {
    color: #6B7280;
    font-size: 12px;
}

QLabel#StatusLabel {
    color: #111827;
    font-size: 12px;
    font-weight: 600;
}

QLabel#CardBadge {
    color: #4B5563;
    font-size: 10px;
    font-weight: 600;
    background-color: #F3F4F6;
    border: 1px solid #E5E7EB;
    border-radius: 6px;
    padding: 3px 8px;
}

QLabel#CoverThumbnail {
    background-color: #F9FAFB;
    border: 1px dashed #D1D5DB;
    border-radius: 8px;
    color: #6B7280;
    font-size: 10px;
    font-weight: 600;
}

QLineEdit#PathEntry {
    background-color: #F9FAFB;
    color: #111827;
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    padding: 8px 12px;
    font-size: 12px;
}

QLineEdit#PathEntry:focus {
    border: 1px solid #2563EB;
    background-color: #FFFFFF;
}

QComboBox {
    background-color: #FFFFFF;
    color: #111827;
    border: 1px solid #E5E7EB;
    border-radius: 8px;
    padding: 7px 12px;
    font-size: 12px;
}

QComboBox::drop-down {
    border: none;
    width: 24px;
}

QComboBox QAbstractItemView {
    background-color: #FFFFFF;
    color: #111827;
    border: 1px solid #E5E7EB;
    selection-background-color: #EFF6FF;
    selection-color: #2563EB;
    outline: none;
}

QPushButton#SecondaryButton {
    background-color: #FFFFFF;
    color: #374151;
    border: 1px solid #D1D5DB;
    border-radius: 8px;
    padding: 8px 14px;
    font-size: 12px;
    font-weight: 600;
}

QPushButton#SecondaryButton:hover {
    background-color: #F9FAFB;
    border-color: #9CA3AF;
}

QPushButton#PrimaryButton {
    background-color: #2563EB;
    color: #FFFFFF;
    border: none;
    border-radius: 10px;
    padding: 12px 24px;
    font-size: 13px;
    font-weight: 700;
}

QPushButton#PrimaryButton:hover {
    background-color: #1D4ED8;
}

QPushButton#PrimaryButton:disabled {
    background-color: #E5E7EB;
    color: #9CA3AF;
}

QPushButton#SuccessButton {
    background-color: #059669;
    color: #FFFFFF;
    border: none;
    border-radius: 8px;
    padding: 10px 18px;
    font-size: 12px;
    font-weight: 700;
}

QPushButton#SuccessButton:hover {
    background-color: #047857;
}

QProgressBar {
    background-color: #E5E7EB;
    border: none;
    border-radius: 3px;
    height: 6px;
}

QProgressBar::chunk {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #2563EB, stop:1 #059669);
    border-radius: 3px;
}

QFrame#StatsRibbon {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    border-radius: 10px;
    padding: 8px 14px;
}

QLabel#StatsText {
    color: #4B5563;
    font-size: 11px;
}

QFrame#ContentCard {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    border-radius: 14px;
}

QScrollArea {
    border: none;
    background-color: transparent;
}

QScrollBar:vertical {
    background: transparent;
    width: 7px;
    margin: 2px;
}

QScrollBar::handle:vertical {
    background: #D1D5DB;
    border-radius: 3px;
    min-height: 24px;
}

QScrollBar::handle:vertical:hover {
    background: #9CA3AF;
}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0px;
}

QCheckBox {
    color: #111827;
    font-size: 13px;
    font-weight: 600;
    spacing: 10px;
}

QCheckBox::indicator {
    width: 18px;
    height: 18px;
    border-radius: 5px;
    border: 1px solid #D1D5DB;
    background: #FFFFFF;
}

QCheckBox::indicator:checked {
    background-color: #2563EB;
    border-color: #2563EB;
}
"""


# ==============================================================================
# 9. MAIN APPLICATION WINDOW
# ==============================================================================

class AppleReportFormatterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.prefs = load_preferences()
        self.worker = None
        self.generated_path = None
        self.current_cover_image = None

        self.setWindowTitle("Folio")
        icon_base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        icon_path = os.path.join(icon_base, "folio.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        self.resize(1020, 780)
        self.setMinimumSize(920, 680)

        self._apply_theme(self.prefs.get("theme", "dark"))
        self._build_ui()
        self._ensure_default_template()

    def _apply_theme(self, theme: str):
        self.setStyleSheet(LIGHT_STYLESHEET if theme == "light" else DARK_STYLESHEET)

    def _toggle_theme(self):
        cur = self.prefs.get("theme", "dark")
        new_theme = "light" if cur == "dark" else "dark"
        self.prefs["theme"] = new_theme
        save_preferences(self.prefs)
        self._apply_theme(new_theme)
        self.theme_btn.setText("Dark Mode" if new_theme == "light" else "Light Mode")

    def _build_ui(self):
        central = QWidget()
        central.setObjectName("CentralWidget")
        self.setCentralWidget(central)

        root_layout = QHBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        root_layout.addStretch(1)

        # Stage (Centered Responsive Column, Width 940px)
        self.stage = QWidget()
        self.stage.setObjectName("StageContainer")
        self.stage.setMinimumWidth(780)
        self.stage.setMaximumWidth(1000)

        stage_layout = QVBoxLayout(self.stage)
        stage_layout.setContentsMargins(20, 18, 20, 18)
        stage_layout.setSpacing(12)

        # 1. Header Bar
        header_row = QHBoxLayout()
        title_box = QHBoxLayout()
        title_box.setSpacing(8)

        self.app_title = QLabel("Folio")
        self.app_title.setObjectName("AppTitle")
        title_box.addWidget(self.app_title)

        pro_lbl = QLabel("v2.0")
        pro_lbl.setObjectName("ProPill")
        title_box.addWidget(pro_lbl)
        header_row.addLayout(title_box)

        header_row.addStretch()

        self.theme_btn = QPushButton("Light Mode" if self.prefs.get("theme") == "dark" else "Dark Mode")
        self.theme_btn.setObjectName("SecondaryButton")
        self.theme_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.theme_btn.setFixedWidth(100)
        self.theme_btn.clicked.connect(self._toggle_theme)
        header_row.addWidget(self.theme_btn)

        stage_layout.addLayout(header_row)

        # 2. Segmented Navigation Control
        nav_frame = QFrame()
        nav_frame.setObjectName("NavSegmented")
        nav_layout = QHBoxLayout(nav_frame)
        nav_layout.setContentsMargins(2, 2, 2, 2)
        nav_layout.setSpacing(4)

        self.nav_group = QButtonGroup(self)
        tabs = [
            ("typesetter", "Typesetter"),
            ("inspector", "Document Inspector"),
            ("rules", "Report Styling"),
            ("history", "Export History")
        ]

        for idx, (key, label) in enumerate(tabs):
            btn = QPushButton(label)
            btn.setObjectName("NavButton")
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setCheckable(True)
            if idx == 0:
                btn.setChecked(True)
            self.nav_group.addButton(btn, idx)
            nav_layout.addWidget(btn)

        self.nav_group.idClicked.connect(self._on_tab_clicked)
        stage_layout.addWidget(nav_frame)

        # 3. Stacked View Pages
        self.stack = QStackedWidget()
        stage_layout.addWidget(self.stack, 1)

        self._init_typesetter_page()
        self._init_inspector_page()
        self._init_rules_page()
        self._init_history_page()

        root_layout.addWidget(self.stage)
        root_layout.addStretch(1)

    # --------------------------------------------------------------------------
    # TAB 1: TYPESETTER STUDIO
    # --------------------------------------------------------------------------
    def _init_typesetter_page(self):
        page = QWidget()
        root = QHBoxLayout(page)
        root.setContentsMargins(0, 6, 0, 0)
        root.setSpacing(16)

        # Left Column: Input Files (60%)
        left_col = QVBoxLayout()
        left_col.setSpacing(12)

        # Card 1: Source Markdown (Primary)
        self.source_drop = DropZoneCard(
            title="1. SOURCE MARKDOWN",
            subtitle="Drop your .md or .txt file with equations, tables, and frontmatter.",
            allowed_exts=[".md", ".markdown", ".txt"]
        )
        self.source_drop.browse_btn.clicked.connect(self._browse_source)
        self.source_drop.fileDropped.connect(self._on_source_path_changed)
        self.source_drop.path_entry.textChanged.connect(self._on_source_path_changed)
        left_col.addWidget(self.source_drop)

        # Card 2: Canva A4 Cover Inserter
        self.cover_drop = CanvaCoverDropCard()
        self.cover_drop.browse_btn.clicked.connect(self._browse_cover)
        self.cover_drop.coverDropped.connect(self._on_cover_set)
        self.cover_drop.coverCleared.connect(self._on_cover_cleared)
        left_col.addWidget(self.cover_drop)

        # Card 3: Master Reference Template
        self.template_drop = DropZoneCard(
            title="3. WORD TEMPLATE (.docx)",
            subtitle="Controls heading styles, margins, fonts, and table formatting.",
            allowed_exts=[".docx", ".dotx"]
        )
        self.template_drop.browse_btn.clicked.connect(self._browse_template)
        self.template_drop.fileDropped.connect(self._on_template_path_changed)
        self.template_drop.path_entry.textChanged.connect(self._on_template_path_changed)
        left_col.addWidget(self.template_drop)

        left_col.addStretch()
        root.addLayout(left_col, 3)

        # Right Column: Summary & Export Panel (40%)
        right_card = QFrame()
        right_card.setObjectName("ContentCard")
        right_col = QVBoxLayout(right_card)
        right_col.setContentsMargins(20, 20, 20, 20)
        right_col.setSpacing(14)

        summary_title = QLabel("EXPORT SUMMARY")
        summary_title.setObjectName("CardTitle")
        right_col.addWidget(summary_title)

        # Live Quick Stats Ribbon
        self.ribbon_frame = QFrame()
        self.ribbon_frame.setObjectName("StatsRibbon")
        ribbon_layout = QVBoxLayout(self.ribbon_frame)
        ribbon_layout.setContentsMargins(12, 12, 12, 12)

        self.ribbon_lbl = QLabel("Select a Markdown file to preview estimated pages, equations, and tables.")
        self.ribbon_lbl.setObjectName("StatsText")
        self.ribbon_lbl.setWordWrap(True)
        ribbon_layout.addWidget(self.ribbon_lbl)
        right_col.addWidget(self.ribbon_frame)

        # Destination Label
        self.dest_lbl = QLabel("Output: [Source]_Polished.docx")
        self.dest_lbl.setObjectName("CardSubtitle")
        self.dest_lbl.setWordWrap(True)
        right_col.addWidget(self.dest_lbl)

        right_col.addStretch()

        # Action Footer inside Right Panel
        status_row = QHBoxLayout()
        self.status_lbl = QLabel("Ready")
        self.status_lbl.setObjectName("StatusLabel")
        status_row.addWidget(self.status_lbl)
        right_col.addLayout(status_row)

        self.progress_bar = QProgressBar()
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setValue(0)
        right_col.addWidget(self.progress_bar)

        self.compile_btn = QPushButton("Create Word Report")
        self.compile_btn.setObjectName("PrimaryButton")
        self.compile_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.compile_btn.setEnabled(False)
        self.compile_btn.clicked.connect(self._start_compilation)
        right_col.addWidget(self.compile_btn)

        self.success_row = QWidget()
        s_layout = QVBoxLayout(self.success_row)
        s_layout.setContentsMargins(0, 4, 0, 0)
        s_layout.setSpacing(8)

        self.open_doc_btn = QPushButton("Open in Microsoft Word")
        self.open_doc_btn.setObjectName("SuccessButton")
        self.open_doc_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.open_doc_btn.clicked.connect(self._open_document)
        s_layout.addWidget(self.open_doc_btn)

        self.open_folder_btn = QPushButton("Reveal in Explorer")
        self.open_folder_btn.setObjectName("SecondaryButton")
        self.open_folder_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.open_folder_btn.clicked.connect(self._reveal_folder)
        s_layout.addWidget(self.open_folder_btn)

        self.success_row.hide()
        right_col.addWidget(self.success_row)

        root.addWidget(right_card, 2)
        self.stack.addWidget(page)

    # --------------------------------------------------------------------------
    # TAB 2: DOCUMENT INSPECTOR & READABILITY
    # --------------------------------------------------------------------------
    def _init_inspector_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        self.insp_content = QWidget()
        self.insp_layout = QVBoxLayout(self.insp_content)
        self.insp_layout.setContentsMargins(16, 16, 16, 16)
        self.insp_layout.setSpacing(14)

        self.insp_empty_lbl = QLabel("Drop or select a Markdown file in the Typesetter tab to inspect its anatomy.")
        self.insp_empty_lbl.setObjectName("CardSubtitle")
        self.insp_empty_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.insp_layout.addWidget(self.insp_empty_lbl)

        scroll.setWidget(self.insp_content)
        layout.addWidget(scroll)
        self.stack.addWidget(page)

    def _refresh_inspector(self):
        src = self.source_drop.path_entry.text().strip()
        if not src or not os.path.exists(src):
            return

        while self.insp_layout.count():
            item = self.insp_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        stats = analyze_markdown_document(src)

        # Title Card
        title_card = QFrame()
        title_card.setObjectName("ContentCard")
        tc_layout = QVBoxLayout(title_card)
        tc_layout.setContentsMargins(16, 14, 16, 14)

        t_lbl = QLabel(stats.get("frontmatter", {}).get("title", stats["filename"]))
        t_lbl.setObjectName("AppTitle")
        t_lbl.setStyleSheet("font-size: 18px;")
        tc_layout.addWidget(t_lbl)

        sub_lbl = QLabel(f"{stats['filepath']}  •  {stats['filesize_kb']} KB")
        sub_lbl.setObjectName("CardSubtitle")
        tc_layout.addWidget(sub_lbl)
        self.insp_layout.addWidget(title_card)

        # 4 Metric Cards Row
        m_row = QHBoxLayout()
        cards = [
            ("Estimated Pages", f"~{stats['est_pages']} pages", f"{stats['word_count']:,} words (~{stats['reading_time_min']} min)"),
            ("Equations", f"{stats['total_equations']}", f"{stats['inline_eq_count']} inline • {stats['block_eq_count']} block"),
            ("Readability", f"Grade {stats['readability']['grade_level']}", stats['readability']['level_desc']),
            ("Callouts / Tables", f"{stats['callout_count']} / {1 if stats['has_tables'] else 0}", "Obsidian elements")
        ]

        for title, val, sub in cards:
            c = QFrame()
            c.setObjectName("ContentCard")
            c_layout = QVBoxLayout(c)
            c_layout.setContentsMargins(12, 10, 12, 10)

            l1 = QLabel(title)
            l1.setObjectName("CardTitle")
            c_layout.addWidget(l1)

            l2 = QLabel(val)
            l2.setStyleSheet("font-size: 18px; font-weight: 700; color: #0A84FF;")
            c_layout.addWidget(l2)

            l3 = QLabel(sub)
            l3.setObjectName("CardSubtitle")
            c_layout.addWidget(l3)
            m_row.addWidget(c)

        self.insp_layout.addLayout(m_row)

        # Target Word Count Tracker
        goal = self.prefs.get("target_word_goal", 3000)
        pct = min(100, int((stats['word_count'] / max(1, goal)) * 100))

        g_card = QFrame()
        g_card.setObjectName("ContentCard")
        g_layout = QVBoxLayout(g_card)
        g_layout.setContentsMargins(16, 12, 16, 12)

        g_h = QHBoxLayout()
        g_title = QLabel("Report Length Goal Tracker")
        g_title.setObjectName("CardTitle")
        g_h.addWidget(g_title)
        g_stat = QLabel(f"{stats['word_count']} / {goal} words ({pct}%)")
        g_stat.setObjectName("CardSubtitle")
        g_h.addWidget(g_stat, alignment=Qt.AlignmentFlag.AlignRight)
        g_layout.addLayout(g_h)

        g_bar = QProgressBar()
        g_bar.setValue(pct)
        g_layout.addWidget(g_bar)
        self.insp_layout.addWidget(g_card)

        # LaTeX Health Card
        health_card = QFrame()
        health_card.setObjectName("ContentCard")
        h_layout = QVBoxLayout(health_card)
        h_layout.setContentsMargins(16, 12, 16, 12)

        is_h = stats["is_latex_healthy"]
        h_title = QLabel("LaTeX Math Syntax: 100% Compliant" if is_h else f"LaTeX Syntax: {len(stats['latex_issues'])} Warnings Detected")
        h_title.setStyleSheet(f"font-size: 13px; font-weight: 700; color: {'#30D158' if is_h else '#FF9F0A'};")
        h_layout.addWidget(h_title)

        if is_h:
            msg = QLabel("All equation delimiters ($...$, $$...$$) and curly braces are balanced and compliant with Word OMML equations.")
            msg.setObjectName("CardSubtitle")
            h_layout.addWidget(msg)
        else:
            for l_no, prev, desc in stats["latex_issues"][:5]:
                err = QLabel(f"Line {l_no}: {desc} — {prev}")
                err.setStyleSheet("color: #FF8080; font-family: Consolas; font-size: 11px;")
                h_layout.addWidget(err)

        self.insp_layout.addWidget(health_card)

        # Frontmatter
        if stats.get("frontmatter"):
            fm_card = QFrame()
            fm_card.setObjectName("ContentCard")
            f_layout = QVBoxLayout(fm_card)
            f_layout.setContentsMargins(16, 12, 16, 12)

            fm_title = QLabel("YAML Frontmatter Metadata")
            fm_title.setObjectName("CardTitle")
            f_layout.addWidget(fm_title)

            for k, v in stats["frontmatter"].items():
                row = QLabel(f"{k}: {v}")
                row.setStyleSheet("font-family: Consolas; font-size: 11px; color: #FFFFFF;")
                f_layout.addWidget(row)

            self.insp_layout.addWidget(fm_card)

        self.insp_layout.addStretch()

    # --------------------------------------------------------------------------
    # TAB 3: REPORT STYLING & RULES
    # --------------------------------------------------------------------------
    def _init_rules_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        content = QWidget()
        c_layout = QVBoxLayout(content)
        c_layout.setContentsMargins(16, 16, 16, 16)
        c_layout.setSpacing(12)

        header_card = QFrame()
        header_card.setObjectName("ContentCard")
        hc_layout = QVBoxLayout(header_card)
        hc_layout.setContentsMargins(16, 14, 16, 14)

        t = QLabel("Report Styling & Document Intelligence")
        t.setObjectName("AppTitle")
        t.setStyleSheet("font-size: 18px;")
        hc_layout.addWidget(t)

        sub = QLabel("Configure executive styling, table auto-fitting, TOC, and running footers.")
        sub.setObjectName("CardSubtitle")
        hc_layout.addWidget(sub)
        c_layout.addWidget(header_card)

        # Preset Theme Selector
        th_card = QFrame()
        th_card.setObjectName("ContentCard")
        th_layout = QVBoxLayout(th_card)
        th_layout.setContentsMargins(16, 12, 16, 12)

        th_lbl = QLabel("Report Theme Palette")
        th_lbl.setObjectName("CardTitle")
        th_layout.addWidget(th_lbl)

        self.theme_combo = QComboBox()
        self.theme_combo.addItems(list(THEME_HEADER_COLORS.keys()))
        self.theme_combo.setCurrentText(self.prefs.get("preset_theme", "Modern Tech (Navy)"))
        self.theme_combo.currentTextChanged.connect(self._on_theme_combo_changed)
        th_layout.addWidget(self.theme_combo)
        c_layout.addWidget(th_card)

        # Rules Switches
        self.switches = {}
        rules = [
            ("smart_math_centering", "Textbook Math Engine: Centered Equations & Vertical Breathers",
             "Automatically detects display equations, horizontally centers them (OMML and paragraph alignment), and adds generous vertical breathing room (12pt before/after) so math never collides with text."),
            ("smart_table_booktabs", "Booktabs Academic Tables & Content-Aware Column Alignment",
             "Applies Springer/IEEE booktabs styling: right-aligns numeric data columns with headers, repeats table headers on page splits (tblHeader), protects rows from slicing (cantSplit), adds zebra striping, and removes harsh vertical cage borders."),
            ("typographic_rhythm", "Typographic Rhythm & Heading Orphan Shield",
             "Harmonizes vertical spacing across headings and enforces 'keep_with_next' so headings are never stranded alone at the bottom of a page without their text."),
            ("list_compression", "List Group Tightening & Whitespace Harmony",
             "Compresses consecutive bullet points and numbered list items into cohesive blocks while adding proper breathing room before normal paragraphs resume."),
            ("docked_captions", "Docked Figure Captions & Centered Media",
             "Horizontally centers figures/charts and locks captions to their parent image (keep_with_next) so captions are never split onto a separate page."),
            ("code_block_framing", "Executive Code Snippet Framing",
             "Frames code blocks with a slate tint, left accent line, and keeps code lines together on the page."),
            ("h1_page_break", "Textbook Chapter Style: Start Major Sections (H1) on Fresh Page",
             "Automatically inserts a clean page break before every top-level Heading 1, just like a formal textbook or published report."),
            ("clean_blank_lines", "Eliminate Accidental Multiple Blank Lines",
             "Detects and collapses redundant empty paragraphs so the document maintains consistent typographic whitespace."),
            ("insert_toc", "Insert Table of Contents (TOC) with Page Break",
             "Automatically injects Microsoft Word's dynamic TOC field on page 2 following the cover page."),
            ("running_footers", "Running Footers with 'Page X of Y' Numbering",
             "Adds subtle right-aligned page numbering to body sections while keeping the Canva cover clean."),
            ("smart_callouts", "Convert Obsidian Callouts to Styled Word Cards",
             "Transforms > [!NOTE], > [!WARNING], > [!TIP] into native Word cards with colored left borders and soft tinting."),
            ("academic_title_block", "Generate Academic Title Banner from Frontmatter",
             "Renders YAML frontmatter (title, author, institution, date) into an executive title block with hairline dividers (suppressed if Canva cover is present)."),
            ("auto_number_headings", "Hierarchical Heading Auto-Numbering",
             "Automatically prepends academic section numbers (1.0 Introduction, 1.1 Background, 1.1.1 Details)."),
            ("strict_latex_guard", "Strict LaTeX Guard & Math Protection",
             "Safeguards against malformed LaTeX without halting document compilation.")
        ]

        for key, title, desc in rules:
            card = QFrame()
            card.setObjectName("ContentCard")
            card_layout = QVBoxLayout(card)
            card_layout.setContentsMargins(16, 12, 16, 12)

            cb = QCheckBox(title)
            cb.setChecked(self.prefs.get(key, True))
            cb.stateChanged.connect(lambda state, k=key: self._on_rule_changed(k, state))
            self.switches[key] = cb
            card_layout.addWidget(cb)

            desc_lbl = QLabel(desc)
            desc_lbl.setObjectName("CardSubtitle")
            desc_lbl.setWordWrap(True)
            card_layout.addWidget(desc_lbl)
            c_layout.addWidget(card)

        c_layout.addStretch()
        scroll.setWidget(content)
        layout.addWidget(scroll)
        self.stack.addWidget(page)

    def _on_theme_combo_changed(self, text: str):
        self.prefs["preset_theme"] = text
        save_preferences(self.prefs)

    def _on_rule_changed(self, key: str, state: int):
        self.prefs[key] = bool(state == 2)
        save_preferences(self.prefs)

    # --------------------------------------------------------------------------
    # TAB 4: EXPORT HISTORY
    # --------------------------------------------------------------------------
    def _init_history_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        self.hist_content = QWidget()
        self.hist_layout = QVBoxLayout(self.hist_content)
        self.hist_layout.setContentsMargins(16, 16, 16, 16)
        self.hist_layout.setSpacing(10)

        scroll.setWidget(self.hist_content)
        layout.addWidget(scroll)
        self.stack.addWidget(page)

    def _refresh_history(self):
        while self.hist_layout.count():
            item = self.hist_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        records = load_history()
        if not records:
            lbl = QLabel("No recent document exports found. Compile a report to populate history.")
            lbl.setObjectName("CardSubtitle")
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.hist_layout.addWidget(lbl)
            return

        header = QHBoxLayout()
        h_title = QLabel("Recent Export History")
        h_title.setObjectName("AppTitle")
        h_title.setStyleSheet("font-size: 16px;")
        header.addWidget(h_title)

        clr_btn = QPushButton("Clear History")
        clr_btn.setObjectName("SecondaryButton")
        clr_btn.setStyleSheet("color: #FF453A;")
        clr_btn.setFixedWidth(100)
        clr_btn.clicked.connect(self._clear_history_clicked)
        header.addWidget(clr_btn)
        self.hist_layout.addLayout(header)

        for rec in records:
            c = QFrame()
            c.setObjectName("ContentCard")
            c_layout = QHBoxLayout(c)
            c_layout.setContentsMargins(16, 12, 16, 12)

            info_box = QVBoxLayout()
            title_text = rec.get("title", os.path.basename(rec.get("output_path", "")))
            if rec.get("has_cover"):
                title_text = f"🖼️ {title_text} [Canva Cover]"
            t = QLabel(title_text)
            t.setStyleSheet("font-size: 13px; font-weight: 700; color: #FFFFFF;")
            info_box.addWidget(t)

            sub = QLabel(f"{rec.get('timestamp', '')}  •  {rec.get('file_size_kb', 0)} KB\n{rec.get('output_path', '')}")
            sub.setObjectName("CardSubtitle")
            sub.setStyleSheet("font-family: Consolas; font-size: 10px;")
            info_box.addWidget(sub)
            c_layout.addLayout(info_box)

            c_layout.addStretch()

            out_p = rec.get("output_path", "")
            btn_open = QPushButton("Open")
            btn_open.setObjectName("SecondaryButton")
            btn_open.setFixedWidth(64)
            btn_open.clicked.connect(lambda _, p=out_p: self._launch_file(p))
            c_layout.addWidget(btn_open)

            btn_reveal = QPushButton("Folder")
            btn_reveal.setObjectName("SecondaryButton")
            btn_reveal.setFixedWidth(64)
            btn_reveal.clicked.connect(lambda _, p=out_p: self._reveal_file(p))
            c_layout.addWidget(btn_reveal)

            self.hist_layout.addWidget(c)

        self.hist_layout.addStretch()

    def _clear_history_clicked(self):
        clear_history()
        self._refresh_history()

    # --------------------------------------------------------------------------
    # CONTROLLER & EVENT HANDLERS
    # --------------------------------------------------------------------------
    def _on_tab_clicked(self, idx: int):
        self.stack.setCurrentIndex(idx)
        if idx == 1:
            self._refresh_inspector()
        elif idx == 3:
            self._refresh_history()

    def _browse_cover(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select A4 Cover Image", "", "Image Files (*.png *.jpg *.jpeg *.webp);;All Files (*.*)")
        if path:
            self.cover_drop.set_cover(path)

    def _on_cover_set(self, path: str):
        self.current_cover_image = path

    def _on_cover_cleared(self):
        self.current_cover_image = None

    def _browse_source(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Source Markdown", "", "Markdown Files (*.md *.markdown *.txt);;All Files (*.*)")
        if path:
            self.source_drop.path_entry.setText(path)

    def _browse_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Master Template", "", "Word Document Template (*.docx *.dotx);;All Files (*.*)")
        if path:
            self.template_drop.path_entry.setText(path)

    def _on_source_path_changed(self, path: str):
        src = path.strip()
        if src and os.path.exists(src):
            stem = os.path.splitext(os.path.basename(src))[0]
            s_dir = os.path.dirname(os.path.abspath(src))
            target = os.path.join(s_dir, f"{stem}_Polished.docx")
            self.dest_lbl.setText(f"Destination: {target}")

            stats = analyze_markdown_document(src)
            self.source_drop.badge_lbl.setText(f"{stats['word_count']} words")
            health_txt = "Valid Math" if stats["is_latex_healthy"] else f"{len(stats['latex_issues'])} Math Warnings"
            ribbon_str = f"~{stats['est_pages']} Pages  •  {stats['word_count']} Words  •  {stats['total_equations']} Equations  •  {stats['callout_count']} Callouts  •  {health_txt}"
            self.ribbon_lbl.setText(ribbon_str)
        else:
            self.dest_lbl.setText("Destination: [Source]_Polished.docx")
            self.source_drop.badge_lbl.setText("Ready")
            self.ribbon_lbl.setText("Waiting for Markdown file to inspect page estimates, equations, and tables...")

        self._update_compile_button()

    def _on_template_path_changed(self, path: str):
        tmpl = path.strip()
        if tmpl and os.path.exists(tmpl):
            self.prefs["last_template_path"] = tmpl
            save_preferences(self.prefs)
            self.template_drop.badge_lbl.setText("Template Active")
        else:
            self.template_drop.badge_lbl.setText("Default")
        self._update_compile_button()

    def _update_compile_button(self):
        src = self.source_drop.path_entry.text().strip()
        tmpl = self.template_drop.path_entry.text().strip()
        valid = bool(src and tmpl and os.path.exists(src) and os.path.exists(tmpl))
        self.compile_btn.setEnabled(valid)

    def _ensure_default_template(self):
        if not self.template_drop.path_entry.text().strip():
            candidate = os.path.join(get_base_path(), "sample_template.docx")
            if os.path.exists(candidate):
                self.template_drop.path_entry.setText(candidate)
            else:
                t_path = os.path.join(get_app_data_dir(), "default_master_template.docx")
                if not os.path.exists(t_path):
                    doc = docx.Document()
                    h1 = doc.styles["Heading 1"]
                    h1.font.name = "Calibri Light"
                    h1.font.size = Pt(20)
                    h1.font.color.rgb = RGBColor(0x00, 0x33, 0x66)
                    h1.font.bold = True
                    doc.save(t_path)
                self.template_drop.path_entry.setText(t_path)

    # --------------------------------------------------------------------------
    # THREADED COMPILATION PIPELINE
    # --------------------------------------------------------------------------
    def _start_compilation(self):
        source = self.source_drop.path_entry.text().strip()
        template = self.template_drop.path_entry.text().strip()

        if not source or not template:
            QMessageBox.warning(self, "Missing Files", "Please select both a Source Markdown and a Master Template.")
            return

        stem = os.path.splitext(os.path.basename(source))[0]
        s_dir = os.path.dirname(os.path.abspath(source))
        target = os.path.join(s_dir, f"{stem}_Polished.docx")

        self.compile_btn.setEnabled(False)
        self.success_row.hide()
        self.progress_bar.setValue(5)
        self.status_lbl.setText("Initializing pipeline...")

        self.worker = CompilationWorker(
            source_md=source,
            template_docx=template,
            output_docx=target,
            options=self.prefs,
            cover_image=self.current_cover_image
        )
        self.worker.progress.connect(self._on_progress)
        self.worker.finished.connect(self._on_finished)
        self.worker.error.connect(self._on_error)
        self.worker.locked_error.connect(self._on_locked)
        self.worker.start()

    def _on_progress(self, msg: str, val: int):
        self.status_lbl.setText(msg)
        self.progress_bar.setValue(val)

    def _on_finished(self, output_path: str):
        self.generated_path = output_path
        self.compile_btn.setEnabled(True)
        self.progress_bar.setValue(100)
        self.status_lbl.setText(f"Completed: {os.path.basename(output_path)}")
        self.success_row.show()

    def _on_locked(self):
        self.compile_btn.setEnabled(True)
        self.progress_bar.setValue(0)
        self.status_lbl.setText("Target file is open in Microsoft Word.")
        QMessageBox.warning(self, "File In Use", "Please close the Word document before generating.")

    def _on_error(self, err_msg: str):
        self.compile_btn.setEnabled(True)
        self.progress_bar.setValue(0)
        self.status_lbl.setText("Compilation encountered an error.")
        QMessageBox.critical(self, "Typesetting Error", f"An error occurred during compilation:\n\n{err_msg}")

    # --------------------------------------------------------------------------
    # LAUNCHERS
    # --------------------------------------------------------------------------
    def _open_document(self):
        if self.generated_path and os.path.exists(self.generated_path):
            self._launch_file(self.generated_path)

    def _reveal_folder(self):
        if self.generated_path and os.path.exists(self.generated_path):
            self._reveal_file(self.generated_path)

    def _launch_file(self, path: str):
        try:
            if os.path.exists(path):
                os.startfile(path)
        except Exception as e:
            QMessageBox.critical(self, "Launch Error", f"Could not open file:\n{e}")

    def _reveal_file(self, path: str):
        try:
            if os.path.exists(path):
                import subprocess
                subprocess.run(["explorer", f"/select,{os.path.normpath(path)}"])
        except Exception as e:
            QMessageBox.critical(self, "Folder Error", f"Could not reveal file in Explorer:\n{e}")


# ==============================================================================
# 10. ENTRY POINT
# ==============================================================================

def main():
    app = QApplication(sys.argv)
    window = AppleReportFormatterApp()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
