"""Explicit Chinese course-report layout and safe selection of final layout.

The profile is a maintained default, not an institutional formatting certificate.
Office font family names belong in the delivered DOCX; renderer substitutions
belong in the rendering environment. No font assets are bundled.
"""
from pathlib import Path
import json

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
CN_REPORT_PATH = ROOT / "profiles/cn_report.json"
CN_REPORT_LAYOUT = json.loads(CN_REPORT_PATH.read_text(encoding="utf-8"))


def set_report_style(style, settings, *, heading=False):
    """Set explicit script-specific font mappings and remove inherited themes."""
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.get_or_add_rFonts()
    for key in list(fonts.attrib):
        if "theme" in key.lower():
            del fonts.attrib[key]
    for key in ("ascii", "hAnsi", "cs"):
        fonts.set(qn("w:" + key), settings["latin"])
    fonts.set(qn("w:eastAsia"), settings["heading"] if heading else settings["cjk"])

    # Built-in Word heading styles may retain an old complex-script size.
    for tag, value, successors in [
        ("szCs", str(round(style.font.size.pt * 2)),
         ("highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign",
          "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath")),
        ("bCs", "1" if style.font.bold else "0",
         ("i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
          "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish",
          "webHidden", "color", "spacing", "w", "kern", "position", "sz",
          "szCs", "highlight", "u", "effect", "lang")),
    ]:
        node = rpr.find(qn("w:" + tag))
        if node is None:
            node = OxmlElement("w:" + tag)
            rpr.insert_element_before(node, *("w:" + x for x in successors))
        node.set(qn("w:val"), value)
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rpr.insert_element_before(lang, "w:eastAsianLayout", "w:specVanish", "w:oMath")
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")
    color = rpr.find(qn("w:color"))
    if color is not None:
        for key in list(color.attrib):
            if "theme" in key.lower():
                del color.attrib[key]
    style.paragraph_format.page_break_before = False
    if heading:
        style.paragraph_format.keep_together = True


