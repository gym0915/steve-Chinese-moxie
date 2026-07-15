#!/usr/bin/env python3
"""Create an A4 adaptive-column pinyin + Tian-grid DOCX from JSON input."""

from __future__ import annotations

import argparse
import json
import math
import re
import tempfile
from pathlib import Path
from typing import Sequence

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

TEMPLATE_PATH = Path(__file__).resolve().parents[1] / "assets" / "template.html"
USABLE_WIDTH_DXA = 10545
MAX_CONTENT_ROWS_PER_PAGE = 13


def load_template_contract() -> dict:
    html = TEMPLATE_PATH.read_text(encoding="utf-8")
    patterns = {
        "grid_color": r"--grid:\s*#([0-9a-fA-F]{6})",
        "accent_color": r"--accent:\s*#([0-9a-fA-F]{6})",
        "muted_color": r"--muted:\s*#([0-9a-fA-F]{3,6})",
        "word_columns": r"\.word-grid\{[^}]*grid-template-columns:\s*repeat\((\d+),",
        "idiom_columns": r"\.idiom-grid\{[^}]*grid-template-columns:\s*repeat\((\d+),",
        "tian_px": r"\.tian\{width:(\d+)px;height:\d+px",
        "pinyin_color": r"--pinyin:\s*#([0-9a-fA-F]{6})",
        "pinyin_px": r"--pinyin-size:\s*(\d+)px",
        "tian_gap_px": r"--tian-gap:\s*(\d+)px",
    }
    values = {}
    for key, pattern in patterns.items():
        match = re.search(pattern, html)
        if not match:
            raise ValueError(f"模板缺少必要样式：{key}")
        value = match.group(1)
        values[key] = int(value) if key in {"word_columns", "idiom_columns", "tian_px", "pinyin_px", "tian_gap_px"} else value.upper()
    if "@page{size:A4portrait" not in re.sub(r"\s+", "", html):
        raise ValueError("模板必须声明 A4 纵向打印")
    return values


TEMPLATE_CONTRACT = load_template_contract()
INK = "1A1A1A"
RED = TEMPLATE_CONTRACT["grid_color"]
ACCENT = TEMPLATE_CONTRACT["accent_color"]
MUTED = TEMPLATE_CONTRACT["muted_color"]
PINYIN_COLOR = TEMPLATE_CONTRACT["pinyin_color"]
PINYIN_PT = math.ceil(TEMPLATE_CONTRACT["pinyin_px"] * 0.75 * 2) / 2
LONG_PINYIN_PT = min(PINYIN_PT, 10.0)
TIAN_DXA = TEMPLATE_CONTRACT["tian_px"] * 15
TIAN_GAP_DXA = TEMPLATE_CONTRACT["tian_gap_px"] * 15
FONT_CN = "Arial Unicode MS"
FONT_CANDIDATES = (
    "/Library/Fonts/Arial Unicode.ttf",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/Supplemental/Songti.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
)


def char_width_for(hanzi_count: int) -> int:
    if hanzi_count < 1:
        raise ValueError("词语不能为空")
    return TIAN_DXA


def columns_for_items(items: Sequence[dict], preferred: int) -> int:
    """Use as many columns as possible without shrinking grids or pinyin."""
    if not items:
        return preferred
    widest_item = max(
        TIAN_DXA * len(item["text"]) + TIAN_GAP_DXA * (len(item["text"]) - 1)
        for item in items
    )
    for columns in range(preferred, 0, -1):
        if widest_item <= USABLE_WIDTH_DXA // columns:
            return columns
    raise ValueError("内容过长，无法放入A4页面")


def validate_items(items: Sequence[dict]) -> list[dict]:
    if not items:
        raise ValueError("至少提供一个词语")
    validated = []
    for index, item in enumerate(items, start=1):
        if not isinstance(item, dict):
            raise ValueError(f"第{index}项必须是对象")
        text = item.get("text")
        pinyin = item.get("pinyin")
        if not isinstance(text, str) or not text.strip():
            raise ValueError(f"第{index}项缺少词语")
        if not isinstance(pinyin, list) or not all(isinstance(x, str) and x.strip() for x in pinyin):
            raise ValueError(f"第{index}项缺少拼音")
        if len(text) != len(pinyin):
            raise ValueError(f"第{index}项的汉字与拼音必须逐字对应")
        validated.append(item)
    return validated


def group_items(items: Sequence[dict]) -> tuple[list[dict], list[dict]]:
    """Place four-character idioms last while preserving order inside each group."""
    words = [item for item in items if len(item["text"]) != 4]
    idioms = [item for item in items if len(item["text"]) == 4]
    return words, idioms


def group_words_by_length(items: Sequence[dict]) -> list[list[dict]]:
    """Group ordinary words by character count while preserving bucket order."""
    buckets = {}
    for item in items:
        buckets.setdefault(len(item["text"]), []).append(item)
    return [buckets[length] for length in sorted(buckets)]


def _font(run, name=FONT_CN, size=Pt(10.5), color=INK, bold=False):
    run.font.name = name
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key in ("ascii", "hAnsi", "eastAsia"):
        rfonts.set(qn(f"w:{key}"), name)


def _margins(cell, top=0, start=0, bottom=0, end=0):
    tcpr = cell._tc.get_or_add_tcPr()
    mar = tcpr.first_child_found_in("w:tcMar")
    if mar is None:
        mar = OxmlElement("w:tcMar")
        tcpr.append(mar)
    for side, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = mar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def _geometry(table, widths, indent=0):
    pr = table._tbl.tblPr
    width = pr.find(qn("w:tblW"))
    if width is None:
        width = OxmlElement("w:tblW")
        pr.append(width)
    width.set(qn("w:w"), str(sum(widths)))
    width.set(qn("w:type"), "dxa")
    ind = pr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        pr.append(ind)
    ind.set(qn("w:w"), str(indent))
    ind.set(qn("w:type"), "dxa")
    layout = pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        pr.append(layout)
    layout.set(qn("w:type"), "fixed")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for value in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(value))
        grid.append(col)
    for row in table.rows:
        for cell, value in zip(row.cells, widths):
            tcw = cell._tc.get_or_add_tcPr().find(qn("w:tcW"))
            if tcw is None:
                tcw = OxmlElement("w:tcW")
                cell._tc.get_or_add_tcPr().append(tcw)
            tcw.set(qn("w:w"), str(value))
            tcw.set(qn("w:type"), "dxa")


def _borders(obj, **edges):
    is_cell = hasattr(obj, "_tc")
    pr = obj._tc.get_or_add_tcPr() if is_cell else obj._tbl.tblPr
    tag = "w:tcBorders" if is_cell else "w:tblBorders"
    borders = pr.find(qn(tag))
    if borders is None:
        borders = OxmlElement(tag)
        pr.append(borders)
    for edge, attrs in edges.items():
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        for key, value in attrs.items():
            node.set(qn(f"w:{key}"), str(value))


def _clear(cell):
    for paragraph in list(cell.paragraphs):
        paragraph._element.getparent().remove(paragraph._element)


def _mark_tian(table):
    desc = OxmlElement("w:tblDescription")
    desc.set(qn("w:val"), "TianGrid")
    table._tbl.tblPr.append(desc)


def _add_tian(cell, size=TIAN_DXA):
    _clear(cell)
    tian = cell.add_table(rows=2, cols=2)
    _mark_tian(tian)
    tian.alignment = WD_TABLE_ALIGNMENT.CENTER
    _geometry(tian, [size // 2, size // 2])
    solid = {"val": "single", "sz": "10", "color": RED}
    dashed = {"val": "dashed", "sz": "4", "color": RED}
    _borders(tian, top=solid, bottom=solid, left=solid, right=solid, insideH=dashed, insideV=dashed)
    half_height_cm = TEMPLATE_CONTRACT["tian_px"] * 2.54 / 96 / 2
    for row in tian.rows:
        row.height = Cm(half_height_cm)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for subcell in row.cells:
            _margins(subcell)
            p = subcell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.add_run(" ")
    trailing = cell.paragraphs[-1]
    trailing.paragraph_format.space_before = Pt(0)
    trailing.paragraph_format.space_after = Pt(0)
    trailing.paragraph_format.line_spacing = Pt(1)


def _add_word(cell, item):
    _clear(cell)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    _margins(cell, top=10, bottom=10)
    syllables = item["pinyin"]
    char_width_for(len(syllables))
    inner_widths = []
    for index in range(len(syllables)):
        if index:
            inner_widths.append(TIAN_GAP_DXA)
        inner_widths.append(TIAN_DXA)
    inner = cell.add_table(rows=2, cols=len(inner_widths))
    inner.alignment = WD_TABLE_ALIGNMENT.CENTER
    _geometry(inner, inner_widths)
    nil = {"val": "nil"}
    _borders(inner, top=nil, bottom=nil, left=nil, right=nil, insideH=nil, insideV=nil)
    for index, syllable in enumerate(syllables):
        column = index * 2
        pinyin_cell = inner.cell(0, column)
        _margins(pinyin_cell)
        nowrap = OxmlElement("w:noWrap")
        pinyin_cell._tc.get_or_add_tcPr().append(nowrap)
        p = pinyin_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1
        pinyin_size = LONG_PINYIN_PT if len(syllable) >= 6 else PINYIN_PT
        _font(p.add_run(syllable), name="Arial", size=Pt(pinyin_size), color=PINYIN_COLOR)
        _add_tian(inner.cell(1, column), TIAN_DXA)
        if index:
            for row_index in range(2):
                spacer = inner.cell(row_index, column - 1)
                _margins(spacer)
    trailing = cell.paragraphs[-1]
    trailing.paragraph_format.space_before = Pt(0)
    trailing.paragraph_format.space_after = Pt(0)
    trailing.paragraph_format.line_spacing = Pt(1)


def _find_cjk_font() -> Path:
    for candidate in FONT_CANDIDATES:
        path = Path(candidate)
        if path.exists():
            return path
    raise RuntimeError("未找到可用于信息栏的中文字体")


def _build_header_images(directory: Path, count: int) -> tuple[Path, Path]:
    font_path = _find_cjk_font()
    meta_font = ImageFont.truetype(str(font_path), 27)
    section_font = ImageFont.truetype(str(font_path), 30)
    meta = Image.new("RGB", (1600, 130), "white")
    draw = ImageDraw.Draw(meta)
    draw.line((0, 5, 1600, 5), fill="#1a1a1a", width=5)
    draw.line((0, 124, 1600, 124), fill="#1a1a1a", width=5)
    labels = ["姓名：____________", "班级：__________", "日期：______月______日", "得分：__________"]
    centers = [205, 570, 1020, 1420]
    for label, center in zip(labels, centers):
        box = draw.textbbox((0, 0), label, font=meta_font)
        draw.text((center - (box[2] - box[0]) / 2, 46), label, font=meta_font, fill="#1a1a1a")
    meta_path = directory / "meta.png"
    meta.save(meta_path, dpi=(300, 300))

    section = Image.new("RGB", (1600, 92), "white")
    draw = ImageDraw.Draw(section)
    draw.rectangle((0, 15, 13, 77), fill=f"#{ACCENT}")
    draw.text((36, 24), "看拼音写词语", font=section_font, fill="#1a1a1a")
    count_text = f"共{count}题"
    draw.text((270, 30), count_text, font=meta_font, fill="#888888")
    section_path = directory / "section.png"
    section.save(section_path, dpi=(300, 300))
    return meta_path, section_path


def _add_header_images(doc, count: int, directory: Path):
    meta_path, section_path = _build_header_images(directory, count)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.add_run().add_picture(str(meta_path), width=Cm(18.6))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.add_run().add_picture(str(section_path), width=Cm(18.6))


def _chunk(items: Sequence[dict], size: int) -> list[list[dict]]:
    return [list(items[start:start + size]) for start in range(0, len(items), size)]


def _content_rows(items: Sequence[dict]) -> list[tuple[str, int, list[dict]]]:
    words, idioms = group_items(items)
    rows = []
    for group in group_words_by_length(words):
        columns = columns_for_items(group, TEMPLATE_CONTRACT["word_columns"])
        rows.extend(("词语", columns, row) for row in _chunk(group, columns))
    if idioms:
        columns = columns_for_items(idioms, TEMPLATE_CONTRACT["idiom_columns"])
        rows.extend(("成语", columns, row) for row in _chunk(idioms, columns))
    return rows


def _build_group_label_image(directory: Path, label: str) -> Path:
    font = ImageFont.truetype(str(_find_cjk_font()), 32)
    canvas = Image.new("RGB", (150, 54), "white")
    draw = ImageDraw.Draw(canvas)
    draw.text((0, 5), label, font=font, fill="#1a1a1a")
    path = directory / f"group-{'words' if label == '词语' else 'idioms'}.png"
    canvas.save(path, dpi=(300, 300))
    return path


def _add_group_label(doc, label: str, directory: Path):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(_build_group_label_image(directory, label)), width=Cm(1.4))


def _add_group_table(doc, rows: Sequence[list[dict]], cols: int):
    grid = doc.add_table(rows=len(rows), cols=cols)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    outer_column_width = USABLE_WIDTH_DXA // cols
    _geometry(grid, [outer_column_width] * cols)
    nil = {"val": "nil"}
    _borders(grid, top=nil, bottom=nil, left=nil, right=nil, insideH=nil, insideV=nil)
    for row in grid.rows:
        row.height = Cm(1.64)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        tr_pr = row._tr.get_or_add_trPr()
        cant_split = OxmlElement("w:cantSplit")
        tr_pr.append(cant_split)
    for row_index, items in enumerate(rows):
        for col_index in range(cols):
            cell = grid.cell(row_index, col_index)
            _margins(cell)
            if col_index < len(items):
                _add_word(cell, items[col_index])
            else:
                _clear(cell)
                cell.add_paragraph("")


def create_document(items: Sequence[dict], output: str | Path) -> Path:
    items = validate_items(items)
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(0.8)
    section.left_margin = section.right_margin = Cm(1.2)
    normal = doc.styles["Normal"]
    normal.font.name = FONT_CN
    normal.font.size = Pt(10.5)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_CN)
    normal.paragraph_format.space_after = Pt(0)
    with tempfile.TemporaryDirectory() as tmp:
        content_rows = _content_rows(items)
        pages = _chunk(content_rows, MAX_CONTENT_ROWS_PER_PAGE)
        for page_index, page_rows in enumerate(pages):
            if page_index:
                doc.add_page_break()
            _add_header_images(doc, len(items), Path(tmp))
            group_start = 0
            shown_label = None
            while group_start < len(page_rows):
                label = page_rows[group_start][0]
                columns = page_rows[group_start][1]
                group_end = group_start + 1
                while (
                    group_end < len(page_rows)
                    and page_rows[group_end][0] == label
                    and page_rows[group_end][1] == columns
                ):
                    group_end += 1
                if label != shown_label:
                    _add_group_label(doc, label, Path(tmp))
                    shown_label = label
                _add_group_table(
                    doc,
                    [row for _, _, row in page_rows[group_start:group_end]],
                    columns,
                )
                group_start = group_end
        doc.save(output)
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_json", type=Path, help="UTF-8 JSON with an items array")
    parser.add_argument("output_docx", type=Path)
    args = parser.parse_args()
    payload = json.loads(args.input_json.read_text(encoding="utf-8"))
    create_document(payload.get("items", []), args.output_docx)
    print(args.output_docx)


if __name__ == "__main__":
    main()
