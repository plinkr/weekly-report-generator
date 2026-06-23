#!/usr/bin/env python3
"""
docx_builder.py - Generates the weekly report in .docx format.

"""

import contextlib
import locale
from datetime import date
from typing import Optional

import docx
from docx.document import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips, RGBColor

from git_changelog import DayData, CommitEntry

FONT_NAME = "Times New Roman"
COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)

# Sizes in points (Pt); internally they are half-points in .docx
SZ_TITLE = 24  # Pt -> sz=48 (Pt*2)
SZ_DATES = 12  # Pt -> sz=24
SZ_DAY_HDR = 18  # Pt -> sz=36
SZ_COMMIT_TTL = 14  # Pt -> sz=28
SZ_COMMIT_BOD = 12  # Pt -> sz=24
SZ_SECTION = 16  # Pt -> sz=32
SZ_ITEM = 12  # Pt -> sz=24

# Left indent for git-cliff sections
INDENT_SECTION = Twips(709)

DIAS_ES = {
    0: "Lunes",
    1: "Martes",
    2: "Miércoles",
    3: "Jueves",
    4: "Viernes",
    5: "Sábado",
    6: "Domingo",
}


@contextlib.contextmanager
def _temp_locale(locale_name: Optional[str]):
    """Temporarily sets the locale and restores it afterward."""
    saved = None
    try:
        saved = locale.setlocale(locale.LC_TIME)
    except Exception:
        pass

    try:
        if locale_name:
            try:
                locale.setlocale(locale.LC_TIME, locale_name)
            except Exception:
                try:
                    locale.setlocale(locale.LC_TIME, f"{locale_name}.UTF-8")
                except Exception:
                    try:
                        locale.setlocale(locale.LC_TIME, f"{locale_name}.utf8")
                    except Exception:
                        pass
        else:
            try:
                locale.setlocale(locale.LC_TIME, "")
            except Exception:
                pass
        yield
    finally:
        if saved:
            try:
                locale.setlocale(locale.LC_TIME, saved)
            except Exception:
                pass


def _get_day_name(d: date, locale_name: Optional[str] = None) -> str | None:
    """Gets the localized capitalized weekday name for the given date."""
    try:
        with _temp_locale(locale_name):
            day_name = d.strftime("%A")
            return day_name.capitalize()
    except Exception:
        is_english = False
        if locale_name and locale_name.lower().startswith("en"):
            is_english = True
        else:
            try:
                current_loc = locale.setlocale(locale.LC_TIME)
                if current_loc and current_loc.lower().startswith("en"):
                    is_english = True
            except Exception:
                pass

        if is_english:
            dias_en = {
                0: "Monday", 1: "Tuesday", 2: "Wednesday", 3: "Thursday",
                4: "Friday", 5: "Saturday", 6: "Sunday"
            }
            return dias_en.get(d.weekday(), "")
        else:
            return DIAS_ES.get(d.weekday(), "")


def _strftime_localized(d: date, fmt: str, locale_name: Optional[str] = None) -> str:
    """Formats a date using strftime with a localized setting."""
    try:
        with _temp_locale(locale_name):
            return d.strftime(fmt)
    except Exception:
        return d.strftime(fmt)


def _set_run_font(run, size_pt: float, bold: bool = False, italic: bool = False):
    """Applies Times New Roman, black color, size, bold, and italic formatting to a run."""
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = COLOR_BLACK
    rPr = run._r.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:eastAsia"), FONT_NAME)
    rFonts.set(qn("w:cs"), FONT_NAME)
    existing = rPr.find(qn("w:rFonts"))
    if existing is not None:
        rPr.remove(existing)
    rPr.insert(0, rFonts)


def _para_no_spacing(para):
    """Removes automatic spacing before/after the paragraph and defines spacing below."""
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(6)


def _set_left_indent(para, twips_val):
    """Sets left indentation (supports integers/floats or Length instances)."""
    if hasattr(twips_val, "emu"):
        para.paragraph_format.left_indent = twips_val
    else:
        para.paragraph_format.left_indent = Twips(int(twips_val))


def _add_title(doc: Document, text: str):
    """Main title of the report (sz=48, bold)."""
    p = doc.add_paragraph()
    _para_no_spacing(p)
    r = p.add_run(text)
    _set_run_font(r, SZ_TITLE, bold=True)


def _add_dates_line(doc: Document, week_start: date, week_end: date, locale_name: Optional[str] = None,
                    date_format: str = "%d/%m/%Y"):
    """Dates line: 'Fechas: Domingo DD/MM/YYYY - Sábado DD/MM/YYYY'."""
    p = doc.add_paragraph()
    _para_no_spacing(p)
    r1 = p.add_run("Fechas: ")
    _set_run_font(r1, SZ_DATES, bold=True)
    dia_inicio = _get_day_name(week_start, locale_name)
    dia_fin = _get_day_name(week_end, locale_name)
    formatted_start = _strftime_localized(week_start, date_format, locale_name)
    formatted_end = _strftime_localized(week_end, date_format, locale_name)
    r2 = p.add_run(
        f"{dia_inicio} {formatted_start} - "
        f"{dia_fin} {formatted_end}"
    )
    _set_run_font(r2, SZ_DATES, bold=False)


def _add_day_header(doc: Document, d: date, locale_name: Optional[str] = None, date_format: str = "%d/%m/%Y"):
    """Day header: e.g. '17/06/2026 - Miércoles'."""
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    _para_no_spacing(p)
    formatted_date = _strftime_localized(d, date_format, locale_name)
    day_name = _get_day_name(d, locale_name)
    r = p.add_run(f"{formatted_date} - {day_name}")
    _set_run_font(r, SZ_DAY_HDR, bold=True)


def _capitalize_first_letter(text: str) -> str:
    """Capitalizes only the first character of the text, keeping the rest unchanged."""
    if not text:
        return text
    return text[0].upper() + text[1:]


def _add_commit_title(doc: Document, text: str):
    """Commit/task title: sz=28, bold, indented to INDENT_SECTION."""
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    _para_no_spacing(p)
    p.paragraph_format.left_indent = INDENT_SECTION
    r = p.add_run(text)
    _set_run_font(r, SZ_COMMIT_TTL, bold=True)


def _add_commit_body(doc: Document, text: str):
    """
    Commit description (body): sz=24, normal.
    Adds paragraphs indented to Twips(1080) to align with the title,
    preserving line breaks and lists appropriately.
    """
    if not text:
        return

    # Parse raw text into structured paragraphs/lists
    paragraphs = []
    current_para = []
    for line in text.splitlines():
        line_str = line.strip()
        if not line_str:
            if current_para:
                paragraphs.append(" ".join(current_para))
                current_para = []
        elif line_str.startswith(("- ", "* ", "+ ", "1. ", "2. ", "3. ", "4. ", "5. ", "6. ", "7. ", "8. ", "9. ")):
            if current_para:
                paragraphs.append(" ".join(current_para))
                current_para = []
            paragraphs.append(line_str)
        else:
            current_para.append(line_str)
    if current_para:
        paragraphs.append(" ".join(current_para))

    for p_text in paragraphs:
        if not p_text:
            continue
        p_text = _capitalize_first_letter(p_text)
        p = doc.add_paragraph()
        _para_no_spacing(p)
        p.paragraph_format.left_indent = Twips(1080)
        p.paragraph_format.first_line_indent = Twips(0)
        r = p.add_run(p_text)
        _set_run_font(r, SZ_COMMIT_BOD, bold=False)


def _add_section_header(doc: Document, section_name: str):
    """Clean git-cliff section header, larger than commit_title, in bold and italic."""
    import re
    # 1. Remove markdown/numeric prefixes and HTML comments
    cleaned = re.sub(r'^[#\s]+', '', section_name)
    cleaned = re.sub(r'<!--.*?-->', '', cleaned)
    cleaned = re.sub(r'^\s*\d+[\s.\-:]*', '', cleaned)
    cleaned = cleaned.strip()

    # 2. Ensure it ends with a colon
    if cleaned and not cleaned.endswith(':'):
        cleaned += ':'

    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    _para_no_spacing(p)
    _set_left_indent(p, INDENT_SECTION)
    r = p.add_run(cleaned)
    _set_run_font(r, SZ_SECTION, bold=True, italic=True)


def _add_cliff_item(doc: Document, entry: CommitEntry):
    """git-cliff list item: '- *(scope)* Message', sz=24, indented."""
    parts = []
    if entry.scope:
        parts.append(f"*({entry.scope})* ")
    if entry.breaking:
        parts.append("[**breaking**] ")
    parts.append(_capitalize_first_letter(entry.message))

    p = doc.add_paragraph()
    _para_no_spacing(p)
    _set_left_indent(p, INDENT_SECTION)
    r = p.add_run("- " + "".join(parts))
    _set_run_font(r, SZ_ITEM, bold=False)


def _add_merge_header(doc: Document, merge_msg: str):
    """
    Production release line:
    'Subida a Producción. `develop` into `main`, ...'
    sz=28, bold: same as _add_commit_title.
    """
    lines = merge_msg.splitlines()
    first_line = lines[0].strip() if lines else ""
    body_lines = lines[1:] if len(lines) > 1 else []

    # Build clean text from the first line of the merge message
    text = _format_merge_message(first_line)
    _add_commit_title(doc, text)

    # If there is a body, add it indented, preserving its structure
    if body_lines:
        body_text = "\n".join(body_lines)
        _add_merge_body(doc, body_text)


def _add_merge_body(doc: Document, text: str):
    """
    Adds the body of the merge message, preserving lines and basic structure.
    """
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue

        p = doc.add_paragraph()
        _para_no_spacing(p)
        p.paragraph_format.left_indent = Twips(1080)
        p.paragraph_format.first_line_indent = Twips(0)

        is_header = stripped.startswith("#")
        clean_line = stripped.lstrip("#").strip()

        r = p.add_run(clean_line if is_header else line)
        _set_run_font(r, SZ_COMMIT_BOD, bold=is_header)


def _format_merge_message(raw: str) -> str:
    """
    Transforms the git merge message into readable text for the report.
    Examples:
      "Merge branch 'develop' into main"
      -> "Subida a Producción. `develop` into `main`"
    """
    import re
    # Pattern: Merge branch 'X' into Y
    m = re.match(r"Merge branch ['\"]?(\S+?)['\"]?\s+into\s+(\S+)", raw, re.IGNORECASE)
    if m:
        src = m.group(1).strip("'\"")
        dst = m.group(2).strip("'\"")
        return f"Subida a Producción. `{src}` into `{dst}`"

    # Pattern: Merge pull request #N from branch into dest (with optional extras)
    m2 = re.match(r"Merge pull request #(\d+) from (\S+?)\s+into\s+(\S+?)(?:,.*)?$", raw, re.IGNORECASE)
    if m2:
        src = m2.group(2)
        dst = m2.group(3)
        if "/" in src:
            src = src.split("/", 1)[1]
        if "," in raw:
            extras = raw.split(",", 1)[1].strip()
            return f"Subida a Producción. `{src}` into `{dst}`, {extras}"
        return f"Subida a Producción. `{src}` into `{dst}`"

    # Pattern: Merge pull request #N from branch
    m3 = re.match(r"Merge pull request #(\d+) from (\S+)(?:,.*)?$", raw, re.IGNORECASE)
    if m3:
        src = m3.group(2)
        if "/" in src:
            src = src.split("/", 1)[1]
        if "," in raw:
            extras = raw.split(",", 1)[1].strip()
            return f"Subida a Producción. `{src}` into `main`, {extras}"
        return f"Subida a Producción. `{src}` into `main`"

    # Fallback
    return f"Subida a Producción. {raw}"


def build_docx(
        daily_data: dict,
        week_start: date,
        week_end: date,
        output_path: str,
        locale_name: Optional[str] = None,
        date_format: str = "%d/%m/%Y",
):
    """
    Generates the Word document for the weekly report.

    Args:
        daily_data:  Dict 'YYYY-MM-DD' -> DayData (from git_changelog.build_daily_data)
        week_start:  First day of the week
        week_end:    Last day of the week
        output_path: Output path for the .docx
        locale_name: Optional locale identifier (e.g., 'es_ES.UTF-8')
        date_format: Date format string (default: '%d/%m/%Y')
    """
    doc = docx.Document()

    section = doc.sections[0]
    section.page_width = Twips(11906)  # A4 width
    section.page_height = Twips(16838)  # A4 height
    section.left_margin = Twips(1440)  # 1 inch margins
    section.right_margin = Twips(1440)
    section.top_margin = Twips(1440)
    section.bottom_margin = Twips(1440)

    # Remove the initial empty paragraph that python-docx adds by default
    if doc.paragraphs and doc.paragraphs[0].text == "":
        p0 = doc.paragraphs[0]._element
        p0.getparent().remove(p0)

    # Report Header
    _add_title(doc, "Informe de Avances - Semana de Desarrollo")
    _add_dates_line(doc, week_start, week_end, locale_name=locale_name, date_format=date_format)

    # Content by day
    from datetime import timedelta
    cur = week_start
    while cur <= week_end:
        key = cur.isoformat()
        day_data: Optional[DayData] = daily_data.get(key)

        has_content = day_data and (
                day_data.merges_to_main or day_data.sections
        )

        if not has_content:
            cur += timedelta(days=1)
            continue

        # Day header
        _add_day_header(doc, cur, locale_name=locale_name, date_format=date_format)

        # Merges to production (first, if any)
        if day_data.merges_to_main:
            for merge_msg in day_data.merges_to_main:
                _add_merge_header(doc, merge_msg)

        # Commits grouped by section
        if day_data.sections:
            for section_name, entries in day_data.sections.items():
                if not entries:
                    continue
                # Section header
                _add_section_header(doc, section_name)

                # Display each commit of this section uniformly
                for entry in entries:
                    title = _capitalize_first_letter(entry.message)
                    if entry.scope:
                        title = f"{title} ({entry.scope})"

                    _add_commit_title(doc, title)

                    if entry.body:
                        _add_commit_body(doc, entry.body)

        cur += timedelta(days=1)

    doc.save(output_path)
    _fix_settings_xml(output_path)


def _fix_settings_xml(path: str):
    """
    Fixes the python-docx issue where w:zoom does not include the mandatory
    w:percent attribute, which causes an OOXML validation error.
    """
    import zipfile, shutil, re

    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/settings.xml":
                    text = data.decode("utf-8")
                    # Add w:percent="100" if w:zoom does not have it
                    text = re.sub(
                        r'<w:zoom\b(?![^>]*w:percent)([^/>]*)(/?)>',
                        r'<w:zoom w:percent="100"\1\2>',
                        text,
                    )
                    data = text.encode("utf-8")
                zout.writestr(item, data)
    shutil.move(tmp, path)
