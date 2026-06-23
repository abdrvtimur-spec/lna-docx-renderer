from io import BytesIO
import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from app.schemas import RenderLnaDocxRequest


FONT_NAME = "Times New Roman"


def render_lna_docx(payload: RenderLnaDocxRequest) -> BytesIO:
    document = Document()
    _setup_document(document)

    _add_approval_header(document, payload)
    _add_title(document, payload.document_title)
    _add_generated_content(document, payload.generated_content)
    _add_sections(document, payload.sections)
    _add_signature(document, payload)

    buffer = BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer


def _setup_document(document: Document) -> None:
    section = document.sections[0]
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)

    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(12)
    _set_style_font(normal)

    for style_name in ("List Bullet", "List Number"):
        if style_name in styles:
            styles[style_name].font.name = FONT_NAME
            styles[style_name].font.size = Pt(12)
            _set_style_font(styles[style_name])


def _add_approval_header(document: Document, payload: RenderLnaDocxRequest) -> None:
    user_data = payload.user_data
    table = document.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    _remove_table_borders(table)

    left = table.cell(0, 0)
    right = table.cell(0, 1)
    left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    _cell_lines(
        left,
        [
            "СОГЛАСОВАНО",
            "",
            "________________________",
            "\"___\" __________ 20__ г.",
        ],
    )
    _cell_lines(
        right,
        [
            "УТВЕРЖДАЮ",
            user_data.director_position,
            user_data.org_name,
            "________________________",
            user_data.director_fio,
            f"Приказ N {user_data.doc_number}",
            f"от {user_data.doc_date}",
        ],
    )

    document.add_paragraph()


def _add_title(document: Document, title: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(14)
    run = paragraph.add_run(title.upper())
    run.bold = True
    run.font.name = FONT_NAME
    run.font.size = Pt(14)
    _set_run_font(run)


def _add_generated_content(document: Document, content: str) -> None:
    for block in _split_blocks(content):
        if _is_bullet(block):
            _add_bullet(document, _clean_bullet(block))
        else:
            _add_body_paragraph(document, block)


def _add_sections(document: Document, sections: list) -> None:
    for section in sections:
        title = section.section_title.strip()
        if title:
            if _is_top_level_section_heading(title):
                _add_section_title(document, title)
            else:
                _add_body_paragraph(document, title)

        for block in _split_blocks(section.content):
            if _is_bullet(block):
                _add_bullet(document, _clean_bullet(block))
            else:
                _add_body_paragraph(document, block)


def _add_section_title(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(8)
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run(text)
    run.bold = True
    run.font.name = FONT_NAME
    run.font.size = Pt(12)
    _set_run_font(run)


def _add_body_paragraph(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.space_after = Pt(6)
    run = paragraph.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(12)
    _set_run_font(run)


def _add_bullet(document: Document, text: str) -> None:
    paragraph = document.add_paragraph(style="List Bullet")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.left_indent = Cm(1.25)
    paragraph.paragraph_format.space_after = Pt(3)
    run = paragraph.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(12)
    _set_run_font(run)


def _add_signature(document: Document, payload: RenderLnaDocxRequest) -> None:
    document.add_section(WD_SECTION.CONTINUOUS)
    for _ in range(2):
        document.add_paragraph()

    user_data = payload.user_data
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.space_before = Pt(12)
    run = paragraph.add_run(f"{user_data.director_position} _____________ {user_data.director_fio}")
    run.font.name = FONT_NAME
    run.font.size = Pt(12)
    _set_run_font(run)


def _cell_lines(cell, lines: list[str]) -> None:
    cell.text = ""
    for index, line in enumerate(lines):
        paragraph = cell.paragraphs[0] if index == 0 else cell.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(2)
        run = paragraph.add_run(line)
        run.font.name = FONT_NAME
        run.font.size = Pt(12)
        if index == 0:
            run.bold = True
        _set_run_font(run)


def _split_blocks(content: str) -> list[str]:
    blocks: list[str] = []
    for block in re.split(r"\r?\n\s*\r?\n", content or ""):
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        if not lines:
            continue

        if all(_is_bullet(line) for line in lines):
            blocks.extend(lines)
        else:
            blocks.append(" ".join(lines))

    return blocks


def _is_bullet(text: str) -> bool:
    return bool(re.match(r"^\s*([-*•]|[0-9]+[.)])\s+", text))


def _clean_bullet(text: str) -> str:
    return re.sub(r"^\s*([-*•]|[0-9]+[.)])\s+", "", text).strip()


def _is_top_level_section_heading(text: str) -> bool:
    return bool(re.match(r"^\d+\.(?!\d)\s+\S+", text.strip()))


def _set_style_font(style) -> None:
    style.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)


def _set_run_font(run) -> None:
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)


def _remove_table_borders(table) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)

    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = borders.find(qn(f"w:{border_name}"))
        if border is None:
            border = OxmlElement(f"w:{border_name}")
            borders.append(border)
        border.set(qn("w:val"), "nil")
