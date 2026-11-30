"""Build a test template of the kind many companies have: layouts only, no example slides, and a
theme still set to Office's default, with the brand painted on the slide master instead
(a dark green band, an orange accent, green Georgia titles).

Usage: python tools/make_layouts_template.py "<output>.potx"
"""
import copy
import io
import sys
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
GREEN, ORANGE = "0B5345", "E67E22"


def widen(part_element, factor):
    for xfrm in part_element.iter(f"{A}xfrm"):
        off, ext = xfrm.find(f"{A}off"), xfrm.find(f"{A}ext")
        if off is not None:
            off.set("x", str(int(int(off.get("x")) * factor)))
        if ext is not None:
            ext.set("cx", str(int(int(ext.get("cx")) * factor)))


def main(out):
    prs = Presentation()  # python-pptx's default: Office theme, Calibri, 4:3
    factor = 13.333 / 10
    prs.slide_width = Inches(13.333)
    master = prs.slide_masters[0]
    widen(master._element, factor)
    for layout in master.slide_layouts:
        widen(layout._element, factor)

    # Draw the brand on a scratch slide, then move the shapes onto the master.
    scratch = prs.slides.add_slide(master.slide_layouts[6])
    band = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, prs.slide_height - Inches(0.4), prs.slide_width, Inches(0.4))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor.from_string(GREEN)
    band.line.fill.background()
    band.text_frame.text = "FERNHILL SUPPLY CO."
    run = band.text_frame.paragraphs[0].runs[0]
    run.font.size, run.font.bold, run.font.name = Pt(10), True, "Georgia"
    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    accent = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.3), Inches(0.9), Inches(0.08))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor.from_string(ORANGE)
    accent.line.fill.background()
    tree = master.shapes._spTree
    for i, el in enumerate([band._element, accent._element]):
        tree.insert(2 + i, copy.deepcopy(el))
    rid = prs.slides._sldIdLst[0].rId
    prs.part.drop_rel(rid)
    prs.slides._sldIdLst.remove(prs.slides._sldIdLst[0])

    # Titles in green Georgia, set on the master's title style (not in the theme).
    lvl1 = master._element.find(f"{P}txStyles/{P}titleStyle/{A}lvl1pPr")
    rpr = lvl1.find(f"{A}defRPr")
    for old in list(rpr):
        if old.tag in (f"{A}solidFill", f"{A}latin"):
            rpr.remove(old)
    fill = etree.Element(f"{A}solidFill")
    etree.SubElement(fill, f"{A}srgbClr", val=GREEN)
    rpr.insert(0, fill)
    latin = etree.Element(f"{A}latin", typeface="Georgia")
    later = [c for c in rpr if c.tag in (f"{A}ea", f"{A}cs", f"{A}sym")]  # latin must come before these
    (later[0].addprevious(latin) if later else rpr.append(latin))

    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
            dst.writestr(item, data)
    print(f"Wrote {out}")


if __name__ == "__main__":
    main(sys.argv[1])
