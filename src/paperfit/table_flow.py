"""Soft pagination hints for ordinary data tables; no manual page breaks."""
import math
import re
import unicodedata

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Length, Pt
from docx.text.paragraph import Paragraph


def _height(paragraph, width):
    """Approximate points, including explicit lines and likely CJK wrapping."""
    style = paragraph.style
    size = max([style.font.size or Pt(11)] +
               [run.font.size or 0 for run in paragraph.runs]) / Pt(1)
    direct, base = paragraph.paragraph_format, style.paragraph_format
    spacing = direct.line_spacing or base.line_spacing or 1.2
    line = spacing.pt if isinstance(spacing, Length) else size * 1.3 * spacing
    padding = sum((getattr(direct, key) or getattr(base, key) or 0) / Pt(1)
                  for key in ('space_before', 'space_after'))
    lines = 0
    for text in paragraph.text.expandtabs().split('\n'):
        units = sum(1 if unicodedata.east_asian_width(c) in 'WFA' else .6 for c in text)
        lines += max(1, math.ceil(units * size / max(1, width)))
    return lines * max(line, size) + padding


def _caption(table):
    node = table._tbl.getprevious()
    if node is None or node.tag != qn('w:p') or node.xpath('./w:pPr/w:sectPr'):
        return None
    p = Paragraph(node, table._parent)
    if (re.match(r'^\s*(?:表|table)\s*[\d一二三四五六七八九十]+(?:[.-]\d+)*(?:[\s:：、]|$)', p.text, re.I)
            or ('caption' in p.style.style_id.lower() and re.match(r'^\s*(?:表|table\b)', p.text, re.I))
            or node.xpath('.//w:instrText[contains(., "SEQ Table")]')):
        return p
    return None


def _flag(row, name, *before):
    props = row._tr.get_or_add_trPr()
    if props.find(qn(name)) is None:
        props.insert_element_before(OxmlElement(name), *before, 'w:tblCellSpacing',
                                    'w:jc', 'w:hidden', 'w:ins', 'w:del', 'w:trPrChange')


def apply(doc, tables=None):
    """Use captioned tables by default, or an explicit selection of body tables.

    Reserve half the text area for surrounding prose, footnotes, and variation
    between renderers. Keep short rows together, never force a tall cell onto
    one page, and leave complex layouts and explicit page breaks alone.
    """
    report = dict(grouped=0, flowing=0, skipped=0)
    sections = list(doc.sections)
    selected = doc.tables if tables is None else tables
    for table in selected:
        caption = _caption(table)
        xml = table._tbl
        if (tables is None and caption is None) or len(table.rows) < 2 or xml.xpath(
            './w:tblPr/w:tblpPr|.//w:tbl|.//w:drawing|.//w:object|.//w:pict|.//m:oMath|'
            './/w:vMerge|.//w:gridSpan|.//w:br[@w:type="page"]|.//w:pageBreakBefore|.//w:sdt'
        ):
            report['skipped'] += 1
            continue
        boundary = xml.xpath('following::w:sectPr[1]')
        sect = next((s for s in sections if s._sectPr in boundary), None)
        if sect is None or not sect.page_height or not sect.page_width:
            report['skipped'] += 1
            continue
        available = (sect.page_height - (sect.top_margin or 0) - (sect.bottom_margin or 0)) / Pt(1)
        width = (sect.page_width - (sect.left_margin or 0) - (sect.right_margin or 0)) / Pt(1)
        heights = []
        rows = list(table.rows)
        for row in rows:
            cells = row.cells
            tallest = max((sum(_height(p, min(width, cell.width.pt if cell.width else width / len(cells)) - 12)
                               for p in cell.paragraphs) for cell in cells), default=0)
            heights.append(max((row.height or 0) / Pt(1), tallest + 2))
        if caption is not None:
            caption.paragraph_format.keep_with_next = True
        if heights[0] < available / 2:
            _flag(rows[0], 'w:tblHeader')
        total = sum(heights) + (_height(caption, width) if caption is not None else 0)
        short = total <= available / 2
        report['grouped' if short else 'flowing'] += 1
        for i, row in enumerate(rows):
            if heights[i] < available / 2:
                _flag(row, 'w:cantSplit', 'w:trHeight', 'w:tblHeader')
            # Stop before the final row so the following paragraph is independent.
            if i + 1 < len(rows) and (short or
                    (i in (0, len(rows)-2) and heights[i] + heights[i+1] < available / 2)):
                for cell in row.cells:
                    for p in cell.paragraphs:
                        p.paragraph_format.keep_with_next = True
    return report


def fit_figures(doc):
    """Constrain generated inline figures to the section and keep their captions.

    Leave room for the inline object's side bearings (~9 pt on each side in
    Writer). Scale the drawing extent only, keeping the original image bytes.
    """
    from docx.enum.shape import WD_INLINE_SHAPE_TYPE
    from docx.shape import InlineShape

    report = dict(checked=0, resized=0, skipped=0)
    sections = list(doc.sections)
    for p in doc.paragraphs:
        if p.style.style_id not in ('AWLearnedFigure', 'AWFigure'):
            continue
        pictures = p._p.xpath('./w:r/w:drawing/wp:inline')
        boundary = p._p.xpath('following::w:sectPr[1]')
        sect = next((s for s in sections if s._sectPr in boundary), None)
        if len(pictures) != 1 or p.text.strip() or sect is None or not sect.page_width or not sect.page_height:
            report['skipped'] += 1
            continue
        shape = InlineShape(pictures[0])
        if shape.type != WD_INLINE_SHAPE_TYPE.PICTURE or min(shape.width, shape.height) <= 0:
            report['skipped'] += 1
            continue
        width = sect.page_width - (sect.left_margin or 0) - (sect.right_margin or 0) - (sect.gutter or 0) - Pt(20)
        height = sect.page_height - (sect.top_margin or 0) - (sect.bottom_margin or 0) - Pt(20)
        node = p._p.getnext()
        caption = Paragraph(node, p._parent) if node is not None and node.tag == qn('w:p') else None
        if caption is not None and caption.style.style_id in ('AWLearnedCaption', 'AWCaption', 'Caption'):
            p.paragraph_format.keep_with_next = True
            caption.paragraph_format.keep_together = True
            height -= Pt(_height(caption, width / Pt(1)))
        scale = min(1, width / shape.width, height / shape.height)
        if scale <= 0:
            report['skipped'] += 1
            continue
        report['checked'] += 1
        if scale < 1:
            shape.width = round(shape.width * scale)
            shape.height = round(shape.height * scale)
            report['resized'] += 1
    return report
