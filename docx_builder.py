"""
将 AI 生成的 HTML / Markdown / 纯文本转为格式统一的 .docx 字节流。
前端直接下载即可使用，无需手动调格式。
"""

import io
import re
import logging
from html.parser import HTMLParser
from typing import List, Optional

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

logger = logging.getLogger(__name__)

# ── 字体与排版常量 ──
FONT_BODY = "仿宋"
FONT_HEADING = "黑体"
FONT_EN = "Times New Roman"

HEADING_SIZES = {1: Pt(22), 2: Pt(18), 3: Pt(16), 4: Pt(14)}
BODY_SIZE = Pt(14)
LINE_SPACING = Pt(28)


# ===================== 内容节点 =====================

class _Node:
    __slots__ = ("kind", "text", "level", "bold", "rows")

    def __init__(self, kind: str, text: str = "", level: int = 0,
                 bold: bool = False, rows: Optional[List[List[str]]] = None):
        self.kind = kind        # heading | paragraph | table
        self.text = text
        self.level = level      # 1-4（仅 heading 有效）
        self.bold = bold
        self.rows = rows or []


# ===================== HTML 解析器 =====================

class _HTMLParser(HTMLParser):
    """提取 h1-h4 / p / table / b / strong / br 等常见标签"""

    def __init__(self):
        super().__init__()
        self.nodes: List[_Node] = []
        self._tags: List[str] = []
        self._buf = ""
        self._bold = False
        self._in_table = False
        self._table_rows: List[List[str]] = []
        self._row: List[str] = []
        self._cell = ""

    # ── starttag ──
    def handle_starttag(self, tag: str, attrs):
        tag = tag.lower()
        self._tags.append(tag)
        if tag in ("h1", "h2", "h3", "h4", "p"):
            self._flush()
        elif tag in ("b", "strong"):
            self._bold = True
        elif tag == "table":
            self._flush()
            self._in_table = True
            self._table_rows = []
        elif tag == "tr":
            self._row = []
        elif tag in ("td", "th"):
            self._cell = ""
        elif tag == "br":
            self._buf += "\n"

    # ── endtag ──
    def handle_endtag(self, tag: str):
        tag = tag.lower()
        if self._tags and self._tags[-1] == tag:
            self._tags.pop()

        if tag in ("h1", "h2", "h3", "h4"):
            text = self._buf.strip()
            if text:
                self.nodes.append(_Node("heading", text, level=int(tag[1])))
            self._buf = ""
        elif tag in ("b", "strong"):
            self._bold = False
        elif tag == "table":
            if self._table_rows:
                self.nodes.append(_Node("table", rows=self._table_rows))
            self._in_table = False
        elif tag == "tr":
            self._table_rows.append(self._row)
        elif tag in ("td", "th"):
            self._row.append(self._cell.strip())
        elif tag == "p":
            self._flush()

    def handle_data(self, data: str):
        if self._in_table and self._tags and self._tags[-1] in ("td", "th"):
            self._cell += data
        else:
            self._buf += data

    def _flush(self):
        text = self._buf.strip()
        if text:
            self.nodes.append(_Node("paragraph", text, bold=self._bold))
        self._buf = ""

    def close(self):
        self._flush()
        super().close()


# ===================== Markdown 解析 =====================

def _parse_markdown(text: str) -> List[_Node]:
    nodes: List[_Node] = []
    for line in text.split("\n"):
        s = line.strip()
        if not s:
            continue
        m = re.match(r"^(#{1,4})\s+(.*)", s)
        if m:
            nodes.append(_Node("heading", m.group(2).strip(), level=len(m.group(1))))
        else:
            bold = s.startswith("**") and s.endswith("**")
            if bold:
                s = s[2:-2]
            nodes.append(_Node("paragraph", s, bold=bold))
    return nodes


# ===================== 自动选择解析方式 =====================

def _parse(raw: str) -> List[_Node]:
    if not raw or not raw.strip():
        return [_Node("paragraph", "（内容为空）")]

    if re.search(r"<(h[1-4]|p|table|div|br|b|strong)\b", raw, re.I):
        parser = _HTMLParser()
        parser.feed(raw)
        parser.close()
        if parser.nodes:
            return parser.nodes

    return _parse_markdown(raw)


# ===================== docx 工具函数 =====================

def _font(run, cn: str, en: str, size, bold=False, color=None):
    run.font.size = size
    run.font.bold = bold
    run.font.name = en
    run.font.element.rPr.rFonts.set(qn("w:eastAsia"), cn)
    if color:
        run.font.color.rgb = color


def _spacing(para, line=LINE_SPACING, before=Pt(0), after=Pt(6)):
    fmt = para.paragraph_format
    fmt.line_spacing = line
    fmt.space_before = before
    fmt.space_after = after


def _add_table(doc: Document, rows: List[List[str]]):
    if not rows:
        return
    n_cols = max(len(r) for r in rows)
    tbl = doc.add_table(rows=len(rows), cols=n_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"

    for i, row_data in enumerate(rows):
        for j, cell_text in enumerate(row_data):
            if j >= n_cols:
                break
            cell = tbl.cell(i, j)
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(cell_text)
            is_hdr = (i == 0)
            _font(run, FONT_BODY, FONT_EN, Pt(12), bold=is_hdr,
                   color=RGBColor(255, 255, 255) if is_hdr else None)

        # 表头行加蓝色底色
        if i == 0:
            for j in range(n_cols):
                tc_pr = tbl.cell(i, j)._element.get_or_add_tcPr()
                shd = tc_pr.makeelement(
                    qn("w:shd"),
                    {qn("w:fill"): "4472C4", qn("w:val"): "clear"},
                )
                tc_pr.append(shd)


# ===================== 公开 API =====================

def build_docx(content: str, title: Optional[str] = None) -> bytes:
    """
    将 AI 输出（HTML / Markdown / 纯文本）转为 .docx bytes。

    Parameters
    ----------
    content : str
        AI 生成的原始内容（HTML 或 Markdown 皆可）。
    title : str, optional
        文档首页标题，为空则不添加。

    Returns
    -------
    bytes
        可直接写入文件或作为 HTTP 响应体的 docx 二进制。
    """
    doc = Document()

    # ── 页面：A4 ──
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)

    # ── 正文默认样式 ──
    ns = doc.styles["Normal"]
    ns.font.name = FONT_EN
    ns.font.size = BODY_SIZE
    ns.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_BODY)

    # ── 标题样式 ──
    for lvl in range(1, 5):
        name = f"Heading {lvl}"
        if name in doc.styles:
            hs = doc.styles[name]
            hs.font.name = FONT_EN
            hs.font.size = HEADING_SIZES[lvl]
            hs.font.bold = True
            hs.font.color.rgb = RGBColor(0, 0, 0)
            hs.element.rPr.rFonts.set(qn("w:eastAsia"), FONT_HEADING)

    # ── 大标题 ──
    if title:
        tp = doc.add_paragraph()
        tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = tp.add_run(title)
        _font(r, FONT_HEADING, FONT_EN, Pt(26), bold=True)
        _spacing(tp, before=Pt(60), after=Pt(30))

    # ── 正文内容 ──
    for node in _parse(content):
        if node.kind == "heading":
            lvl = min(max(node.level, 1), 4)
            p = doc.add_heading(node.text, level=lvl)
            for r in p.runs:
                _font(r, FONT_HEADING, FONT_EN, HEADING_SIZES[lvl], bold=True)
            _spacing(p, before=Pt(12), after=Pt(6))

        elif node.kind == "paragraph":
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(0.74)
            r = p.add_run(node.text)
            _font(r, FONT_BODY, FONT_EN, BODY_SIZE, bold=node.bold)
            _spacing(p)

        elif node.kind == "table":
            _add_table(doc, node.rows)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
