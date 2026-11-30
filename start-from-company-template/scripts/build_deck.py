"""Build a deck from a copy of the company template, following a small JSON plan.

Usage: python build_deck.py <deck.pptx> <plan.json> <output.pptx>

<deck.pptx> is the copy template_to_doc.py made. The plan lists the finished deck's slides in
order; every example slide not listed is removed. Each entry either reuses an example slide
("from", its 1-based index in describe_template.py, usable more than once) or adds a slide on one
of the template's layouts ("layout", by name). Then, all optional:

  "texts":  {"<shape name>" | "id:<shape id>" | "title" | "subtitle" | "body": "text" or ["paragraph", ...], ...}
            ("subtitle" and "body" find a layout slide's placeholders without knowing their names)
  "table":  {"shape": "<name or id:..>", "rows": [["header", ...], ["cell", ...], ...]}
  "chart":  {"shape": "<name or id:..>", "categories": [...],
             "series": [{"name": "...", "values": [...]}, ...], "numberFormat": "0.0",
             "dataLabels": true}   (dataLabels: show each value on the chart)
  "notes":  "speaker notes"
  "addTable": {"rows": [["header", ...], ["cell", ...], ...], "area": "<shape name or id:..>"}
  "addChart": {"type": "column" | "bar" | "line" | "pie" | "stacked column" | "stacked bar",
               "categories": [...], "series": [...], "numberFormat": "0.0", "dataLabels": true,
               "area": "<shape name or id:..>"}
             For content the template has no example table or chart for. The new table or chart
             takes the place of the slide's empty content placeholder (or of the shape named in
             "area") and is styled from the template's theme colours, fonts and example chart text,
             so it looks like part of the template. Prefer an example slide when one fits.
  "columns": n   (reused slides only) make the example's repeated columns (cards, steps, pillars)
             n wide: the first column is copied n times over the same width and gap, and named
             like the original with numbers 1..n ("Number 1" ... "Number 6"). Apply before texts.
             Use it when the content has more or fewer items than the example holds.

and at the top level, optionally: "properties": {"title": "...", "subject": "..."}.

Example:
  {"slides": [
     {"from": 1, "texts": {"title": "Q3 business review", "Subtitle 2": "Dana Whitfield | 26 Nov"}},
     {"from": 3, "texts": {"title": "North's shortfall explains the miss"},
      "chart": {"shape": "Chart", "categories": ["North", "South"],
                "series": [{"name": "Plan", "values": [3.4, 2.95]}, {"name": "Actual", "values": [2.98, 3.05]}]}},
     {"from": 3, "texts": {"title": "Pipeline by stage"}, "chart": {...}},
     {"layout": "Title and Content", "texts": {"title": "Three decisions", "id:3": ["One", "Two", "Three"]}}]}

A reused slide keeps its layout, decoration and pictures. Each copy gets its own chart parts, so the
deck opens in PowerPoint and Edit Data shows each chart's own figures.
"""
import copy
import json
import re
import sys

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt
from pptx.opc.package import Part
from pptx.parts.chart import ChartPart
from pptx.parts.embeddedpackage import EmbeddedXlsxPart

sys.path.insert(0, __import__("os").path.dirname(__import__("os").path.abspath(__file__)))
import brand  # noqa: E402
from slide_layout import rebuild_columns, reflow_columns  # noqa: E402

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
RT_LAYOUT = "/slideLayout"
RT_NOTES = "/notesSlide"
RT_SLIDE = "relationships/slide"
# Parts that hold one slide's own content: copied, never shared between slides.
OWN_PART_TYPES = ("/chart", "/diagramData", "/diagramLayout", "/diagramQuickStyle", "/diagramColors",
                  "/diagramDrawing", "/package", "/oleObject", "/control", "/tags", "/chartUserShapes",
                  "/chartStyle", "/chartColorStyle", "/themeOverride")


def fail(msg):
    sys.exit(f"build_deck: {msg}")


def is_own(reltype):
    return any(reltype.endswith(t) or t + "s" in reltype for t in OWN_PART_TYPES) and not reltype.endswith("/image")


def name_template(partname):
    """'/ppt/charts/chart3.xml' -> '/ppt/charts/chart%d.xml'"""
    return re.sub(r"\d+(\.\w+)$", r"%d\1", str(partname)) if re.search(r"\d+\.\w+$", str(partname)) \
        else re.sub(r"(\.\w+)$", r"%d\1", str(partname))


def copy_part(part, package, copied):
    """A new part with the same content and its own copies of per-slide children."""
    if part in copied:
        return copied[part]
    partname = package.next_partname(name_template(part.partname))
    if isinstance(part, ChartPart):
        new = ChartPart.load(partname, part.content_type, package, part.blob)
    elif isinstance(part, EmbeddedXlsxPart):
        new = EmbeddedXlsxPart.load(partname, part.content_type, package, part.blob)
    else:
        new = Part.load(partname, part.content_type, package, part.blob)
    copied[part] = new
    mapping = {}
    for rel in list(part.rels.values()):
        if rel.is_external:
            mapping[rel.rId] = new.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif is_own(rel.reltype):
            mapping[rel.rId] = new.relate_to(copy_part(rel.target_part, package, copied), rel.reltype)
        else:
            mapping[rel.rId] = new.relate_to(rel.target_part, rel.reltype)
    element = getattr(new, "_element", None)
    if element is not None:
        remap_ids(element, mapping)
    elif mapping and any(k != v for k, v in mapping.items()):
        # A part held as bytes (for example a SmartArt drawing): rewrite its r:ids in the XML text.
        blob = new.blob.decode("utf-8")
        for old, nid in mapping.items():
            blob = re.sub(rf'(r:\w+=")({re.escape(old)})(")', rf"\g<1>{nid}\3", blob)
        new._blob = blob.encode("utf-8")
    return new


def remap_ids(element, mapping):
    for el in element.iter():
        for key in list(el.attrib):
            if key.startswith("{%s}" % R_NS) and el.attrib[key] in mapping:
                el.attrib[key] = mapping[el.attrib[key]]


def duplicate(prs, src):
    package = prs.part.package
    dst = prs.slides.add_slide(src.slide_layout)
    tree = dst.shapes._spTree
    for child in list(tree)[2:]:
        tree.remove(child)
    for child in list(src.shapes._spTree)[2:]:
        tree.append(copy.deepcopy(child))
    src_bg = src._element.cSld.bg
    if src_bg is not None:
        dst._element.cSld.insert(0, copy.deepcopy(src_bg))
    mapping, slide_links, copied = {}, set(), {}
    for rel in list(src.part.rels.values()):
        if rel.reltype.endswith(RT_LAYOUT) or rel.reltype.endswith(RT_NOTES):
            continue
        if rel.is_external:
            mapping[rel.rId] = dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        elif rel.reltype.endswith(RT_SLIDE):
            slide_links.add(rel.rId)  # jump-to-slide links: the target may be removed, so drop them
        elif is_own(rel.reltype):
            mapping[rel.rId] = dst.part.relate_to(copy_part(rel.target_part, package, copied), rel.reltype)
        else:
            mapping[rel.rId] = dst.part.relate_to(rel.target_part, rel.reltype)  # pictures, media: shared
    for el in list(dst._element.iter()):
        for key in list(el.attrib):
            if key.startswith("{%s}" % R_NS) and el.attrib[key] in slide_links:
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
                break
    remap_ids(dst._element, mapping)
    return dst


def find_shape(slide, ref):
    if ref == "title":
        if slide.shapes.title is None:
            fail(f"slide has no title placeholder (shapes: {[s.name for s in slide.shapes]})")
        return slide.shapes.title
    if ref in ("subtitle", "body"):  # a layout slide's placeholders, by kind
        wanted = ("SUBTITLE",) if ref == "subtitle" else ("BODY", "OBJECT")
        for s in slide.placeholders:
            kind = str(s.placeholder_format.type)
            if s.placeholder_format.idx != 0 and any(w in kind for w in wanted):
                return s
        fail(f"slide has no {ref} placeholder (shapes: {[s.name for s in slide.shapes]})")
    if isinstance(ref, int) or str(ref).startswith("id:"):
        sid = int(str(ref).split(":")[-1])
        for s in slide.shapes:
            if s.shape_id == sid:
                return s
    else:
        for s in slide.shapes:
            if s.name == ref:
                return s
    fail(f"no shape {ref!r} on the slide (shapes: {[f'{s.name} (id:{s.shape_id})' for s in slide.shapes]})")


def set_text(text_frame, value):
    """Replace the text, keeping the first run's formatting and each paragraph's style."""
    paras = value if isinstance(value, list) else str(value).split("\n")
    txBody = text_frame._txBody
    existing = txBody.findall("{%s}p" % A_NS)
    if not existing:
        text_frame.text = "\n".join(paras)
        return
    for i, text in enumerate(paras):
        if i < len(existing):
            p = existing[i]
        else:
            p = copy.deepcopy(existing[-1])
            existing[-1].addnext(p)
            existing.append(p)
        runs = p.findall("{%s}r" % A_NS)
        for extra in p.findall("{%s}br" % A_NS) + p.findall("{%s}fld" % A_NS) + runs[1:]:
            p.remove(extra)
        if runs:
            runs[0].find("{%s}t" % A_NS).text = text
        else:
            r = etree.SubElement(p, "{%s}r" % A_NS)
            end = p.find("{%s}endParaRPr" % A_NS)
            if end is not None:
                rpr = copy.deepcopy(end)
                rpr.tag = "{%s}rPr" % A_NS
                r.append(rpr)
                p.remove(end)
                p.append(r)
                p.append(end)
            etree.SubElement(r, "{%s}t" % A_NS).text = text
    for p in existing[len(paras):]:
        txBody.remove(p)


def fill_table(shape, rows):
    if not shape.has_table:
        fail(f"{shape.name} is not a table")
    tbl = shape.table._tbl
    trs = tbl.tr_lst
    ncols = len(shape.table.columns)
    for r in rows:
        if len(r) != ncols:
            fail(f"table {shape.name} has {ncols} columns; a row has {len(r)}")
    while len(trs) < len(rows):
        new = copy.deepcopy(trs[-1])
        trs[-1].addnext(new)
        trs = tbl.tr_lst
    for extra in trs[len(rows):]:
        tbl.remove(extra)
    for r, values in enumerate(rows):
        for c, value in enumerate(values):
            set_text(shape.table.cell(r, c).text_frame, "" if value is None else str(value))


def fill_chart(shape, spec):
    if not shape.has_chart:
        fail(f"{shape.name} is not a chart")
    data = CategoryChartData(number_format=spec["numberFormat"]) if spec.get("numberFormat") else CategoryChartData()
    data.categories = spec["categories"]
    for s in spec["series"]:
        if len(s["values"]) != len(spec["categories"]):
            fail(f"series {s['name']!r} has {len(s['values'])} values for {len(spec['categories'])} categories")
        data.add_series(s["name"], s["values"])
    shape.chart.replace_data(data)
    if not shape.chart.has_title:
        shape.chart.has_title = False  # stops PowerPoint titling a one-series chart with the series name
    if len(spec["series"]) == 1 and shape.chart.has_legend:
        shape.chart.has_legend = False  # one series: the title says what it is
    if spec.get("dataLabels"):
        show_labels(shape.chart, spec.get("numberFormat"))
    start_at_zero(shape.chart)


def start_at_zero(chart):
    """Bars measured from zero: an axis starting at 2.7 makes small gaps look large."""
    try:
        axis = chart.value_axis
    except ValueError:  # pie charts have no value axis
        return
    if "BAR" in str(chart.chart_type) or "COLUMN" in str(chart.chart_type):
        series = [[v or 0 for v in s.values] for plot in chart.plots for s in plot.series]
        values = [v for s in series for v in s]
        if "STACKED" in str(chart.chart_type) and series:
            values = [sum(col) for col in zip(*series)]  # the bar is the stack's total
        if values and min(values) >= 0:
            axis.minimum_scale = 0
            if chart.plots[0].has_data_labels and max(values) > 0:
                axis.maximum_scale = max(values) * 1.15  # room for the label on the longest bar


def show_labels(chart, number_format=None):
    plot = chart.plots[0]
    plot.has_data_labels = True
    labels = plot.data_labels
    labels.show_value = True
    if number_format:
        labels.number_format = number_format
        labels.number_format_is_linked = False
    if chart.chart_type in OUTSIDE_END_TYPES:
        labels.position = XL_LABEL_POSITION.OUTSIDE_END


# ------------------------------------------------------------- new tables and charts

CHART_TYPES = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
               "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE,
               "stacked column": XL_CHART_TYPE.COLUMN_STACKED, "stacked bar": XL_CHART_TYPE.BAR_STACKED}
OUTSIDE_END_TYPES = (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED, XL_CHART_TYPE.PIE)


def content_area(slide, prs, ref):
    """(x, y, cx, cy) for a new table or chart, removing the shape whose place it takes."""
    shape = find_shape(slide, ref) if ref else None
    if shape is None:
        for ph in slide.placeholders:
            kind = str(ph.placeholder_format.type)
            if ph.placeholder_format.idx != 0 and not any(k in kind for k in ("TITLE", "DATE", "FOOTER", "SLIDE_NUMBER")) \
                    and not (ph.has_text_frame and ph.text_frame.text.strip()):
                shape = ph
                break
    if shape is not None:
        box = (shape.left, shape.top, shape.width, shape.height)
        shape._element.getparent().remove(shape._element)
        if None not in box:
            return box
    title = slide.shapes.title
    margin = int(prs.slide_width * 0.06)
    top = (title.top + title.height + Pt(12)) if title is not None and title.top is not None else margin
    return margin, top, prs.slide_width - 2 * margin, prs.slide_height - top - margin


def _fill(cell, colour):
    """Fill a table cell with a theme colour name ("tx2") or, for a template whose theme is
    Office's default, a brand colour painted on the template ("#0B5345")."""
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall("{%s}solidFill" % A_NS) + tcPr.findall("{%s}noFill" % A_NS):
        tcPr.remove(old)
    fill = etree.Element("{%s}solidFill" % A_NS)
    if colour.startswith("#"):
        etree.SubElement(fill, "{%s}srgbClr" % A_NS, val=colour[1:])
    else:
        etree.SubElement(fill, "{%s}schemeClr" % A_NS, val=colour)
    for tag in ("lnL", "lnR", "lnT", "lnB"):
        for old in tcPr.findall("{%s}%s" % (A_NS, tag)):
            tcPr.remove(old)
    lines = []
    for tag in ("lnL", "lnR", "lnT", "lnB"):  # hairlines between rows only, no box around cells
        ln = etree.Element("{%s}%s" % (A_NS, tag), w="0" if tag in ("lnL", "lnR") else "9525")
        if tag in ("lnL", "lnR"):
            etree.SubElement(ln, "{%s}noFill" % A_NS)
        else:
            solid = etree.SubElement(ln, "{%s}solidFill" % A_NS)
            etree.SubElement(solid, "{%s}srgbClr" % A_NS, val="D9D9D9")
        lines.append(ln)
    for i, ln in enumerate(lines + [fill]):
        tcPr.insert(i, ln)


NUMERIC = re.compile(r"[\s$€£+\-−(~]*[\d][\d.,]*\s*(%|[kmbKMB]n?|pts?|pp|x)?\)?")


def _numeric(text):
    return bool(NUMERIC.fullmatch((text or "").strip()))


def add_table(slide, prs, spec, look):
    rows = [["" if v is None else str(v) for v in r] for r in spec["rows"]]
    if not rows or not rows[0]:
        fail("addTable needs rows, the first one the header")
    ncols = len(rows[0])
    if any(len(r) != ncols for r in rows):
        fail("addTable: every row needs as many cells as the header")
    x, y, cx, cy = content_area(slide, prs, spec.get("area"))
    # Table text a step below the template's body text (14 pt for an 18 pt body), 12-18 pt.
    size = max(12, min(18, round(look["bodyPt"] * 0.75))) - (2 if len(rows) > 7 else 0)
    row_h = Pt(size * 2.2)
    frame = slide.shapes.add_table(len(rows), ncols, x, y, cx, min(cy, row_h * len(rows)))
    frame.name = spec.get("name", "Table")
    table = frame.table
    style = table._tbl.tblPr.find("{%s}tableStyleId" % A_NS)
    if style is not None:
        table._tbl.tblPr.remove(style)  # styled below from the theme, not from a built-in style
    lengths = [max(len(r[c]) for r in rows) + 6 for c in range(ncols)]  # widths follow the text
    for c, col in enumerate(table.columns):
        col.width = Emu(int(cx * lengths[c] / sum(lengths)))
    numeric_cols = {c for c in range(1, ncols) if rows[1:] and all(_numeric(r[c]) or not r[c] for r in rows[1:])}
    for r, values in enumerate(rows):
        table.rows[r].height = row_h
        for c, text in enumerate(values):
            cell = table.cell(r, c)
            cell.text = text
            if look["generic"]:  # the theme is Office's: use the colours painted on the template
                _fill(cell, "#" + look["palette"][0] if r == 0 else ("bg1" if r % 2 else "#F2F2F2"))
            else:
                _fill(cell, "tx2" if r == 0 else ("bg1" if r % 2 else "bg2"))
            cell.margin_left = cell.margin_right = Pt(8)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                if c in numeric_cols:
                    p.alignment = PP_ALIGN.RIGHT
                for run in p.runs:
                    run.font.size = Pt(size)
                    run.font.bold = r == 0
                    run.font.color.theme_color = MSO_THEME_COLOR.BACKGROUND_1 if r == 0 else MSO_THEME_COLOR.TEXT_1
                    if look["font"]:
                        run.font.name = look["font"]
    return frame


def example_chart_text(prs):
    """Font size and colour of the template's own example chart text, if it has a chart."""
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_chart:
                for rpr in shape.chart._chartSpace.iter("{%s}defRPr" % A_NS):
                    clr = rpr.find(".//{%s}srgbClr" % A_NS)
                    return (int(rpr.get("sz")) / 100 if rpr.get("sz") else None,
                            clr.get("val") if clr is not None else None)
    return None, None


def add_chart(slide, prs, spec, text_style, look):
    kind = spec.get("type", "column")
    if kind not in CHART_TYPES:
        fail(f"addChart: type {kind!r} is not one of {list(CHART_TYPES)}")
    data = CategoryChartData(number_format=spec["numberFormat"]) if spec.get("numberFormat") else CategoryChartData()
    data.categories = spec["categories"]
    for s in spec["series"]:
        if len(s["values"]) != len(spec["categories"]):
            fail(f"addChart: series {s['name']!r} has {len(s['values'])} values for {len(spec['categories'])} categories")
        data.add_series(s["name"], s["values"])
    x, y, cx, cy = content_area(slide, prs, spec.get("area"))
    frame = slide.shapes.add_chart(CHART_TYPES[kind], x, y, cx, cy, data)
    frame.name = spec.get("name", "Chart")
    chart = frame.chart
    chart.has_title = False  # the slide title says what the chart shows
    size, colour = text_style
    chart.font.size = Pt(size or max(12, min(16, round(look["bodyPt"] * 0.5))))
    if colour:
        chart.font.color.rgb = RGBColor.from_string(colour)
    if look["font"]:
        chart.font.name = look["font"]
    chart.has_legend = len(spec["series"]) > 1 or kind == "pie"
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    if kind != "pie":
        plot = chart.plots[0]
        plot.vary_by_categories = False  # one colour per series, as in the template's charts
        if kind in ("column", "bar", "stacked column", "stacked bar"):
            plot.gap_width = 80
            if kind in ("column", "bar") and len(spec["series"]) > 1:
                plot.overlap = -10
        chart.value_axis.has_major_gridlines = not spec.get("dataLabels")
        if chart.value_axis.has_major_gridlines:
            chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor.from_string("D9D9D9")
        chart.value_axis.format.line.fill.background()
        chart.value_axis.visible = not spec.get("dataLabels")  # labels on the bars replace the axis
        chart.category_axis.format.line.color.rgb = RGBColor.from_string("BFBFBF")
        chart.category_axis.has_major_gridlines = False
        if kind in ("bar", "stacked bar"):
            chart.category_axis.reverse_order = True  # first category at the top, as it is read
    if look["generic"]:  # the theme is Office's: colour the series with the template's painted colours
        targets = list(chart.plots[0].series[0].points) if kind == "pie" else list(chart.plots[0].series)
        colours = brand.colours_for(look["palette"], len(targets))
        for i, series in enumerate(targets):
            fmt = series.format
            fmt.fill.solid()
            fmt.fill.fore_color.rgb = RGBColor.from_string(colours[i])
            if kind == "line":
                fmt.line.color.rgb = RGBColor.from_string(colours[i])
    if spec.get("dataLabels"):
        show_labels(chart, spec.get("numberFormat"))
    start_at_zero(chart)
    return frame


def main():
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    deck, plan_path, out = sys.argv[1:]
    plan = json.load(open(plan_path, encoding="utf-8-sig"))  # tolerate a BOM (PowerShell writes one)
    prs = Presentation(deck)
    originals = list(prs.slides)
    layouts = {l.name: l for m in prs.slide_masters for l in m.slide_layouts}
    text_style = example_chart_text(prs)
    look = brand.read(deck)

    for n, entry in enumerate(plan.get("slides", []), start=1):
        if "from" in entry:
            idx = entry["from"]
            if not 1 <= idx <= len(originals):
                fail(f"slide {n}: 'from' {idx} is not an example slide (1-{len(originals)})")
            slide = duplicate(prs, originals[idx - 1])
        elif "layout" in entry:
            if entry["layout"] not in layouts:
                fail(f"slide {n}: no layout {entry['layout']!r} (layouts: {list(layouts)})")
            slide = prs.slides.add_slide(layouts[entry["layout"]])
        else:
            fail(f"slide {n}: give 'from' or 'layout'")
        if entry.get("columns"):
            if "from" not in entry:
                fail(f"slide {n}: 'columns' works on a reused example slide")
            tree = slide.shapes._spTree
            next_id = max(int(e.get("id")) for e in tree.iter("{%s}cNvPr" % "http://schemas.openxmlformats.org/presentationml/2006/main")) + 1
            try:
                old, names, _, rows = rebuild_columns(tree, int(entry["columns"]), next_id)
            except ValueError as exc:
                fail(f"slide {n}: {exc}")
            print(f"slide {n}: {old} columns -> {entry['columns']}" + (" in two rows" if rows == 2 else "")
                  + f"; shapes: {', '.join(names[-1])} (last column)")
        for ref, value in (entry.get("texts") or {}).items():
            shape = find_shape(slide, ref)
            if not shape.has_text_frame:
                fail(f"slide {n}: {shape.name} holds no text")
            set_text(shape.text_frame, value)
        if entry.get("table"):
            fill_table(find_shape(slide, entry["table"]["shape"]), entry["table"]["rows"])
        if entry.get("chart"):
            fill_chart(find_shape(slide, entry["chart"]["shape"]), entry["chart"])
        if entry.get("addTable"):
            add_table(slide, prs, entry["addTable"], look)
        if entry.get("addChart"):
            add_chart(slide, prs, entry["addChart"], text_style, look)
        if entry.get("notes"):
            slide.notes_slide.notes_text_frame.text = entry["notes"]
        if "from" in entry:
            for warning in reflow_columns(slide.shapes._spTree):
                print(f"slide {n}: {warning}")

    sld_ids = prs.slides._sldIdLst
    for sld in list(sld_ids)[: len(originals)]:
        prs.part.drop_rel(sld.rId)
        sld_ids.remove(sld)
    for key, value in (plan.get("properties") or {}).items():
        setattr(prs.core_properties, key, value)
    prs.save(out)
    print(f"Saved {out}: {len(prs.slides)} slides; {len(originals)} example slides replaced.")


if __name__ == "__main__":
    main()
