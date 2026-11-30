"""Черновик ВКР в DOCX по ГОСТ 7.32-2017 / ЛНА ИТМО.

Поля 30/15/20/20 мм, Times New Roman 14 пт, интервал 1,5,
абзацный отступ 1,25 см, нумерация снизу по центру.
Рисунки из Markdown, широкие таблицы на альбомном листе.

Запуск из корня репозитория:
    python docs/results/build_docx.py
"""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
SOURCE = HERE / "report.md"
OUTPUT = HERE / "report.docx"

FONT = "Times New Roman"
MONO = "Consolas"
BODY = 14
TABLE = 11
TABLE_WIDE = 9
CAPTION = 12

STRUCTURAL = {
    "АННОТАЦИЯ",
    "СПИСОК СОКРАЩЕНИЙ И УСЛОВНЫХ ОБОЗНАЧЕНИЙ",
    "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
    "ВВЕДЕНИЕ",
    "ЗАКЛЮЧЕНИЕ",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
}

NAMED_TABLES = {
    ("Сокращение", "Расшифровка"),
    ("Термин", "Определение"),
}


def set_run_font(run, *, size: int = BODY, bold: bool = False, mono: bool = False) -> None:
    name = MONO if mono else FONT
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold or None
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.italic = False
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for key in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(key), name)


def set_style_font(style) -> None:
    style.font.name = FONT
    style.font.size = Pt(BODY)
    style.font.color.rgb = RGBColor(0, 0, 0)
    style.font.bold = True
    style.font.italic = False
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for key in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(key), FONT)


def margins(section) -> None:
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)


def page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    run = paragraph.add_run()
    set_run_font(run, size=12)

    def fld(kind: str) -> OxmlElement:
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), kind)
        return el

    begin = fld("begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = fld("separate")
    end = fld("end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    shown = paragraph.add_run("2")
    set_run_font(shown, size=12)
    run2 = paragraph.add_run()
    run2._r.append(end)


def enable_update_fields(doc: Document) -> None:
    settings = doc.settings.element
    node = OxmlElement("w:updateFields")
    node.set(qn("w:val"), "true")
    settings.append(node)


def add_toc(doc: Document) -> None:
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = paragraph.add_run()
    set_run_font(run, size=BODY)

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r' TOC \o "1-2" \h \z \u '
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    placeholder = paragraph.add_run("Откройте файл в Word и обновите поле содержания.")
    set_run_font(placeholder, size=BODY)
    run_end = paragraph.add_run()
    run_end._r.append(end)


def rich(paragraph, text: str, *, size: int = BODY, bold: bool = False) -> None:
    parts = re.split(r"(\*\*[^*]+\*\*|`[^`]+`)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            set_run_font(run, size=size, bold=True)
        elif part.startswith("`") and part.endswith("`"):
            run = paragraph.add_run(part[1:-1])
            set_run_font(run, size=max(size - 2, 9), mono=True)
        else:
            run = paragraph.add_run(part)
            set_run_font(run, size=size, bold=bold)


def body_paragraph(
    doc: Document,
    text: str,
    *,
    center: bool = False,
    right: bool = False,
    indent: bool = True,
    bold: bool = False,
    size: int = BODY,
    space_before: float = 0,
    space_after: float = 0,
    keep_with_next: bool = False,
):
    paragraph = doc.add_paragraph()
    fmt = paragraph.paragraph_format
    if center:
        fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif right:
        fmt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    fmt.space_before = Pt(space_before)
    fmt.space_after = Pt(space_after)
    fmt.first_line_indent = Cm(0) if center or right or not indent else Cm(1.25)
    fmt.keep_with_next = keep_with_next
    fmt.widow_control = True
    rich(paragraph, text, size=size, bold=bold)
    return paragraph


def heading(doc: Document, text: str, level: int, *, center: bool = False, page_break: bool = False) -> None:
    paragraph = doc.add_paragraph(style=f"Heading {level}")
    fmt = paragraph.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    fmt.first_line_indent = Cm(0) if center else Cm(1.25)
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    fmt.space_before = Pt(0 if center else 12)
    fmt.space_after = Pt(12 if center else 6)
    fmt.keep_with_next = True
    fmt.page_break_before = page_break
    fmt.widow_control = True
    rich(paragraph, text, size=BODY, bold=True)


def set_cell_border(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tc_pr.append(borders)


def set_cell_width(cell, width_cm: float) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width_cm * 567)))
    tc_w.set(qn("w:type"), "dxa")
    tc_mar = OxmlElement("w:tcMar")
    for edge in ("top", "left", "bottom", "right"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), "40")
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def add_table(doc: Document, headers: list[str], rows: list[list[str]], widths: list[float], size: int) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    total = sum(widths)
    tbl_w.set(qn("w:w"), str(int(total * 567)))
    tbl_w.set(qn("w:type"), "dxa")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "0")
    tbl_ind.set(qn("w:type"), "dxa")

    tr = table.rows[0]._tr
    tr_pr = tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)

    centered = {"№", "ID", "Сокращение"}

    def fill(cell, text: str, *, bold: bool, center: bool) -> None:
        set_cell_border(cell)
        cell.text = ""
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1.0
        rich(paragraph, text, size=size, bold=bold)

    for i, head in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_width(cell, widths[i])
        fill(cell, head, bold=True, center=True)

    for r_i, row in enumerate(rows):
        for c_i, value in enumerate(row):
            cell = table.rows[r_i + 1].cells[c_i]
            set_cell_width(cell, widths[c_i])
            fill(cell, value, bold=False, center=headers[c_i] in centered)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(6)
    spacer.paragraph_format.first_line_indent = Cm(0)
    spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE


def add_figure(doc: Document, path: Path, caption: str) -> None:
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par.paragraph_format.space_before = Pt(6)
    par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.first_line_indent = Cm(0)
    par.paragraph_format.keep_with_next = True
    run = par.add_run()
    run.add_picture(str(path), width=Cm(15.5))
    cap = doc.add_paragraph()
    fmt = cap.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    fmt.space_before = Pt(6)
    fmt.space_after = Pt(10)
    fmt.first_line_indent = Cm(0)
    rich(cap, caption, size=CAPTION)


def is_sep(line: str) -> bool:
    body = line.strip().replace(" ", "").replace("|", "")
    return bool(body) and set(body) <= {"-", ":"}


def split_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def parse(text: str) -> list[tuple]:
    lines = text.splitlines()
    i = 0
    while i < len(lines) and not lines[i].startswith("## "):
        i += 1
    blocks: list[tuple] = []
    para: list[str] = []

    def flush() -> None:
        nonlocal para
        if not para:
            return
        raw = " ".join(p.strip() for p in para).strip()
        para = []
        if not raw:
            return
        if re.match(r"^Таблица\s+\d+\s+[—\-]", raw):
            blocks.append(("table_caption", raw))
        else:
            blocks.append(("p", raw))

    while i < len(lines):
        stripped = lines[i].strip()
        if stripped.startswith("## "):
            flush()
            blocks.append(("h1", stripped[3:].strip()))
            i += 1
            continue
        if stripped.startswith("### "):
            flush()
            blocks.append(("h2", stripped[4:].strip()))
            i += 1
            continue
        if stripped.startswith("#### "):
            flush()
            blocks.append(("h3", stripped[5:].strip()))
            i += 1
            continue
        img = re.match(r"^!\[(.*)\]\((.+)\)$", stripped)
        if img:
            flush()
            blocks.append(("figure", img.group(1).strip(), img.group(2).strip()))
            i += 1
            continue
        if stripped.startswith("|"):
            flush()
            table_lines: list[str] = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            body = [ln for ln in table_lines if not is_sep(ln)]
            if body:
                headers = split_row(body[0])
                rows = [split_row(ln) for ln in body[1:]]
                blocks.append(("table", headers, rows))
            continue
        if re.match(r"^\d+\.\s+", stripped):
            flush()
            items: list[str] = []
            while i < len(lines):
                cur = lines[i].strip()
                if re.match(r"^\d+\.\s+", cur):
                    items.append(re.sub(r"^\d+\.\s+", "", cur))
                    i += 1
                    continue
                if cur and not cur.startswith("#") and not cur.startswith("|") and not cur.startswith("- "):
                    if items:
                        items[-1] = items[-1] + " " + cur
                    i += 1
                    continue
                break
            blocks.append(("ol", items))
            continue
        if stripped.startswith("- "):
            flush()
            items = []
            while i < len(lines) and lines[i].strip().startswith("- "):
                items.append(lines[i].strip()[2:].strip())
                i += 1
            blocks.append(("ul", items))
            continue
        if not stripped or stripped == "---":
            flush()
            i += 1
            continue
        para.append(stripped)
        i += 1
    flush()
    return blocks


def widths_for(headers: list[str], landscape: bool) -> list[float]:
    n = len(headers)
    usable = 25.2 if landscape else 16.5
    if n == 2:
        return [4.5, usable - 4.5]
    if headers[0] == "№":
        rest = (usable - 1.2) / (n - 1)
        return [1.2] + [rest] * (n - 1)
    if headers[0] == "ID":
        rest = (usable - 2.0) / (n - 1)
        return [2.0] + [rest] * (n - 1)
    if headers[0] == "Критерий":
        first = 3.4 if landscape else 2.8
        rest = (usable - first) / (n - 1)
        return [first] + [rest] * (n - 1)
    if headers[0] == "Имя" or headers[0] == "Название":
        return [4.2, usable - 4.2] if n == 2 else [4.0, usable - 7.5, 3.5]
    return [usable / n] * n


def caption_name(raw: str) -> str:
    m = re.match(r"^Таблица\s+\d+\s+[—\-]\s*(.+)$", raw)
    return m.group(1).strip() if m else raw


def add_footer(section, *, first_empty: bool = False) -> None:
    section.footer.is_linked_to_previous = False
    section.header.is_linked_to_previous = False
    section.different_first_page_header_footer = first_empty
    footer = section.footer
    footer.paragraphs[0].clear()
    page_number(footer.paragraphs[0])
    section.header.paragraphs[0].text = ""
    if first_empty:
        section.first_page_footer.is_linked_to_previous = False
        section.first_page_header.is_linked_to_previous = False
        section.first_page_footer.paragraphs[0].text = ""
        section.first_page_header.paragraphs[0].text = ""


def set_portrait(section) -> None:
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    margins(section)


def set_landscape(section) -> None:
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    margins(section)


def title_page(doc: Document) -> None:
    lines = [
        "МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ",
        "РОССИЙСКОЙ ФЕДЕРАЦИИ",
        "Национальный исследовательский университет ИТМО",
        "Факультет прикладной информатики",
        "Направление подготовки 09.03.03 Прикладная информатика",
        "Образовательная программа «Мобильные и сетевые технологии»",
    ]
    for i, line in enumerate(lines):
        body_paragraph(doc, line, center=True, bold=(i < 2), space_after=0)
    body_paragraph(doc, "ОТЧЕТ", center=True, bold=True, size=16, space_before=28, space_after=0)
    body_paragraph(doc, "по проектному семинару, 7 семестр", center=True)
    body_paragraph(doc, "Черновик выпускной квалификационной работы", center=True)
    body_paragraph(doc, "на тему", center=True, space_before=12)
    body_paragraph(
        doc,
        "«Разработка методики сравнительной оценки подходов к управлению состоянием в одностраничных веб-приложениях на основе факторного анализа качества логических цепочек»",
        center=True,
        bold=True,
        space_after=20,
    )
    for line in (
        "Выполнил:",
        "студент группы К3439",
        "Филатов Арсений Сергеевич",
        "",
        "Руководитель ВКР:",
        "____________________",
        "",
        "Преподаватель семинара:",
        "Федоров Дмитрий Алексеевич",
    ):
        if line:
            body_paragraph(doc, line, right=True, indent=False)
        else:
            body_paragraph(doc, " ", right=True, indent=False)
    body_paragraph(doc, "Санкт-Петербург", center=True, space_before=28)
    body_paragraph(doc, "2026", center=True)


def configure_styles(doc: Document) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(BODY)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.font.bold = False
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r_pr = normal.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    for key in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(key), FONT)

    for level, before in ((1, 12), (2, 10), (3, 8)):
        style = doc.styles[f"Heading {level}"]
        set_style_font(style)
        fmt = style.paragraph_format
        fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
        fmt.space_before = Pt(before)
        fmt.space_after = Pt(6)
        fmt.first_line_indent = Cm(1.25)
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt.keep_with_next = True


def resolve_image(src: str) -> Path:
    raw = Path(src)
    if raw.is_absolute() and raw.exists():
        return raw
    here = (HERE / src).resolve()
    if here.exists():
        return here
    rooted = (ROOT / src.lstrip("./")).resolve()
    if rooted.exists():
        return rooted
    assets = ROOT / "assets" / Path(src).name
    if assets.exists():
        return assets
    raise FileNotFoundError(src)


def render(doc: Document, blocks: list[tuple]) -> None:
    pending_caption: str | None = None
    table_no = 1
    figure_no = 1
    landscape = False

    def ensure_portrait() -> None:
        nonlocal landscape
        if not landscape:
            return
        section = doc.add_section(WD_SECTION.NEW_PAGE)
        set_portrait(section)
        add_footer(section)
        landscape = False

    def ensure_landscape() -> None:
        nonlocal landscape
        if landscape:
            return
        section = doc.add_section(WD_SECTION.NEW_PAGE)
        set_landscape(section)
        add_footer(section)
        landscape = True

    for block in blocks:
        kind = block[0]
        if kind == "h1":
            ensure_portrait()
            title = block[1]
            upper = title.upper()
            structural = upper in STRUCTURAL or upper.startswith("ПРИЛОЖЕНИЕ")
            display = upper if structural else title
            heading(doc, display, 1, center=structural, page_break=True)
            if display == "СОДЕРЖАНИЕ":
                add_toc(doc)
            continue
        if kind == "h2":
            heading(doc, block[1], 2)
            continue
        if kind == "h3":
            heading(doc, block[1], 3)
            continue
        if kind == "table_caption":
            pending_caption = block[1]
            continue
        if kind == "figure":
            ensure_portrait()
            alt, src = block[1], block[2]
            caption = f"Рисунок {figure_no} — {alt}"
            figure_no += 1
            add_figure(doc, resolve_image(src), caption)
            continue
        if kind == "table":
            headers, rows = block[1], block[2]
            named = tuple(headers) in NAMED_TABLES
            wide = len(headers) >= 6
            if wide:
                ensure_landscape()
            else:
                ensure_portrait()
            if not named:
                name = caption_name(pending_caption) if pending_caption else "Сведения"
                pending_caption = None
                label = f"Таблица {table_no} — {name}"
                table_no += 1
                body_paragraph(
                    doc,
                    label,
                    indent=False,
                    space_before=6,
                    space_after=2,
                    keep_with_next=True,
                )
            else:
                pending_caption = None
            size = TABLE_WIDE if wide else TABLE
            add_table(doc, headers, rows, widths_for(headers, landscape), size)
            if wide:
                ensure_portrait()
            continue
        if kind == "ol":
            for idx, item in enumerate(block[1], start=1):
                body_paragraph(doc, f"{idx}. {item}")
            continue
        if kind == "ul":
            for item in block[1]:
                body_paragraph(doc, "— " + item)
            continue
        if kind == "p":
            body_paragraph(doc, block[1])
    ensure_portrait()


def build() -> Path:
    blocks = parse(SOURCE.read_text(encoding="utf-8"))
    doc = Document()
    configure_styles(doc)
    enable_update_fields(doc)

    section = doc.sections[0]
    set_portrait(section)
    add_footer(section, first_empty=True)

    core = doc.core_properties
    core.author = "Филатов Арсений Сергеевич"
    core.title = "Черновик ВКР. Сравнительная оценка подходов к управлению состоянием SPA"
    core.subject = "ГОСТ 7.32-2017"

    title_page(doc)
    render(doc, blocks)

    doc.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    path = build()
    print(path)
