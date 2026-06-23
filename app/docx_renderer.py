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

    # ВАЖНО:
    # Рендерим только один источник тела документа.
    # Нельзя одновременно рендерить generated_content и sections.
    _render_body(document, payload)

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
def _render_body(document: Document, payload: RenderLnaDocxRequest) -> None:
    """
    Универсальная точка рендера тела документа.

    Главное правило:
    - blocks имеют приоритет;
    - затем sections;
    - затем tables;
    - затем generated_content.

    Никогда не рендерим несколько источников тела одновременно.
    """

    blocks = getattr(payload, "blocks", None) or []
    sections = payload.sections or []
    tables = getattr(payload, "tables", None) or []
    generated_content = payload.generated_content or ""

    if blocks:
        _add_blocks(document, blocks)
    elif sections:
        _add_sections(document, sections)
    elif tables:
        _add_tables(document, tables)
    elif generated_content.strip():
        _add_generated_content(document, generated_content)
    else:
        _add_body_paragraph(document, "Текст документа не сформирован.")
def _add_blocks(document: Document, blocks: list[dict]) -> None:
    for block in blocks:
        block_type = str(block.get("type", "")).strip().lower()

        if block_type == "heading":
            text = str(block.get("text", "")).strip()
            if text:
                _add_section_title(document, text)

        elif block_type == "paragraph":
            text = str(block.get("text", "")).strip()
            if text:
                _add_body_paragraph(document, text)

        elif block_type == "bullet":
            text = str(block.get("text", "")).strip()
            if text:
                _add_bullet(document, text)

        elif block_type == "table":
            _add_table_from_block(document, block)

        elif block_type == "page_break":
            document.add_page_break()


def _add_tables(document: Document, tables: list) -> None:
    for table_data in tables:
        title = getattr(table_data, "title", None) or ""
        columns = getattr(table_data, "columns", None) or []
        rows = getattr(table_data, "rows", None) or []

        if title:
            _add_section_title(document, title)

        if not columns:
            continue

        table = document.add_table(rows=1, cols=len(columns))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        header_cells = table.rows[0].cells
        for index, column in enumerate(columns):
            header_cells[index].text = str(column)
            for paragraph in header_cells[index].paragraphs:
                paragraph.paragraph_format.first_line_indent = Cm(0)
                for run in paragraph.runs:
                    run.bold = True
                    run.font.name = FONT_NAME
                    run.font.size = Pt(10)
                    _set_run_font(run)

        for row in rows:
            cells = table.add_row().cells
            for index, value in enumerate(row[:len(columns)]):
                cells[index].text = str(value or "")
                for paragraph in cells[index].paragraphs:
                    paragraph.paragraph_format.first_line_indent = Cm(0)
                    for run in paragraph.runs:
                        run.font.name = FONT_NAME
                        run.font.size = Pt(10)
                        _set_run_font(run)

        document.add_paragraph()


def _add_table_from_block(document: Document, block: dict) -> None:
    title = str(block.get("title", "") or "").strip()
    columns = block.get("columns") or []
    rows = block.get("rows") or []

    if title:
        _add_section_title(document, title)

    if not columns:
        return

    table = document.add_table(rows=1, cols=len(columns))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    header_cells = table.rows[0].cells
    for index, column in enumerate(columns):
        header_cells[index].text = str(column)
        for paragraph in header_cells[index].paragraphs:
            paragraph.paragraph_format.first_line_indent = Cm(0)
            for run in paragraph.runs:
                run.bold = True
                run.font.name = FONT_NAME
                run.font.size = Pt(10)
                _set_run_font(run)

    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row[:len(columns)]):
            cells[index].text = str(value or "")
            for paragraph in cells[index].paragraphs:
                paragraph.paragraph_format.first_line_indent = Cm(0)
                for run in paragraph.runs:
                    run.font.name = FONT_NAME
                    run.font.size = Pt(10)
                    _set_run_font(run)

    document.add_paragraph()

def _add_generated_content(document: Document, content: str) -> None:
    for block in _split_blocks(content):
        if _is_section_heading(block):
            _add_section_title(document, block)
        elif _is_bullet(block):
            _add_bullet(document, _clean_bullet(block))
        else:
            _add_body_paragraph(document, block)


def _add_sections(document: Document, sections: list) -> None:
    for section in sections:
        title = (section.section_title or "").strip()
        section_number = (getattr(section, "section_number", None) or "").strip().rstrip(".")

        if title:
            # Если section_title уже содержит номер, не дублируем.
            if section_number and not title.startswith(f"{section_number}."):
                title = f"{section_number}. {title}"

            _add_section_title(document, title)

        paragraphs = getattr(section, "paragraphs", None) or []

        if paragraphs:
            for paragraph in paragraphs:
                text = _paragraph_to_text(paragraph)
                if text:
                    _add_body_paragraph(document, text)
            continue

        content = section.content or ""
        for block in _split_blocks(content):
            if _is_section_heading(block):
                _add_section_title(document, block)
            elif _is_bullet(block):
                _add_bullet(document, _clean_bullet(block))
            else:
                _add_body_paragraph(document, block)
                
def _paragraph_to_text(paragraph) -> str:
    if isinstance(paragraph, str):
        return paragraph.strip()

    if isinstance(paragraph, dict):
        number = str(paragraph.get("number") or "").strip().rstrip(".")
        text = str(paragraph.get("text") or "").strip()
        return f"{number}. {text}".strip() if number else text

    number = str(getattr(paragraph, "number", "") or "").strip().rstrip(".")
    text = str(getattr(paragraph, "text", "") or "").strip()

    return f"{number}. {text}".strip() if number else text
def _add_section_title(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(12)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.keep_with_next = True

    run = paragraph.add_run(text)
    run.bold = True
    run.font.name = FONT_NAME
    run.font.size = Pt(12)
    _set_run_font(run)
def _add_body_paragraph(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Cm(1.25)
    paragraph.paragraph_format.space_after = Pt(3)
    paragraph.paragraph_format.line_spacing = 1.15

    run = paragraph.add_run(text)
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
    value = content or ""
    value = value.replace("\r\n", "\n").replace("\r", "\n")

    # Убираем служебные строки, если они случайно пришли от Writer.
    value = re.sub(r"^\s*СОГЛАСОВАНО.*$", "", value, flags=re.MULTILINE | re.IGNORECASE)
    value = re.sub(r"^\s*УТВЕРЖДАЮ.*$", "", value, flags=re.MULTILINE | re.IGNORECASE)
    value = re.sub(r"^.*протокол.*$", "", value, flags=re.MULTILINE | re.IGNORECASE)
    value = re.sub(r"^.*подпись.*$", "", value, flags=re.MULTILINE | re.IGNORECASE)

    # Убираем маркированность у заголовков, если модель вернула "• Общие положения 1.1..."
    value = re.sub(
        r"(^|\n)\s*[-*•]\s+(?=[А-ЯЁA-Z][^\n]{2,120}\s+\d+\.\d+\.?)",
        r"\1",
        value,
        flags=re.IGNORECASE,
    )

    # Если заголовок раздела склеился с пунктом:
    # "Общие положения 1.1. Текст" → "Общие положения\n1.1. Текст"
    value = re.sub(
        r"(^|\n)([А-ЯЁA-Z][^.:\n]{3,120}?)\s+(?=\d+\.\d+\.?\s+)",
        r"\1\2\n",
        value,
    )

    # Перенос перед крупными разделами:
    # "... 2. Основные задачи" → "\n2. Основные задачи"
    value = re.sub(r"\s+(?=\d+\.\s+[А-ЯЁA-Z])", "\n", value)

    # Перенос перед пунктами:
    # "... 1.2. Служба" → "\n1.2. Служба"
    value = re.sub(r"\s+(?=\d+\.\d+\.?\s+)", "\n", value)

    blocks = []

    for line in value.split("\n"):
        line = line.strip()
        if not line:
            continue

        # Убираем "Вводная часть", если она пришла от модели.
        if line.lower() == "вводная часть":
            continue

        blocks.append(line)

    return blocks


def _is_bullet(text: str) -> bool:
    return bool(re.match(r"^\s*[-*•]\s+", text))


def _clean_bullet(text: str) -> str:
    return re.sub(r"^\s*[-*•]\s+", "", text).strip()

def _is_top_level_section_heading(text: str) -> bool:
    return bool(re.match(r"^\d+\.(?!\d)\s+\S+", text.strip()))
def _is_section_heading(text: str) -> bool:
    return _is_top_level_section_heading(text)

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
