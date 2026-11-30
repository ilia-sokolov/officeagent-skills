"""Describe what a template offers, so the agent can pick from it instead of designing its own.

Usage: python describe_template.py <file.pptx|file.docx>
       python describe_template.py --summary <template> [<template> ...]

Run template_to_doc.py first to describe a .potx/.dotx in full. --summary accepts templates
directly and prints one line per file, to choose the template that fits the work.

PowerPoint: the layouts, and every example slide with its shapes (name, kind, text), charts (type,
series, categories), tables (size, first row) and repeated columns (how many cards, steps or
pillars it holds, and which shapes make one column). Word: styles in use, headings, content controls,
tables and header/footer text. Prints JSON.
"""
import atexit
import json
import os
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from slide_layout import describe_columns  # noqa: E402


def short(text, n=120):
    text = " ".join((text or "").split())
    return text if len(text) <= n else text[: n - 1] + "…"


def describe_pptx(path):
    from pptx import Presentation
    from pptx.util import Emu

    prs = Presentation(path)
    pt = lambda emu: round(Emu(emu).pt) if emu is not None else None
    out = {"format": "powerpoint", "slideWidthPt": pt(prs.slide_width), "slideHeightPt": pt(prs.slide_height),
           "layouts": [], "slides": []}
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            out["layouts"].append({"name": layout.name,
                                   "placeholders": [f"{p.placeholder_format.type}".split(".")[-1].split(" ")[0].lower()
                                                    for p in layout.placeholders]})
    for i, slide in enumerate(prs.slides, start=1):
        item = {"index": i, "layout": slide.slide_layout.name, "shapes": []}
        for shp in slide.shapes:
            s = {"name": shp.name, "id": shp.shape_id}
            if shp.is_placeholder:
                s["placeholder"] = f"{shp.placeholder_format.type}".split(".")[-1].split(" ")[0].lower()
            if shp.has_chart:
                ch = shp.chart
                plot = ch.plots[0] if len(ch.plots) else None
                s["kind"] = "chart"
                s["chartType"] = str(ch.chart_type).split(".")[-1].split(" ")[0]
                s["categories"] = [str(c) for c in plot.categories] if plot is not None else []
                s["series"] = [sr.name for sr in plot.series] if plot is not None else []
            elif shp.has_table:
                t = shp.table
                s["kind"] = "table"
                s["rows"], s["columns"] = len(t.rows), len(t.columns)
                s["firstRow"] = [short(c.text, 40) for c in t.rows[0].cells]
                s["bottomPt"] = pt(shp.top + shp.height) if shp.top is not None else None
            elif shp.shape_type is not None and "PICTURE" in str(shp.shape_type):
                s["kind"] = "picture"
            elif shp.has_text_frame and shp.text_frame.text.strip():
                s["kind"] = "text"
                s["text"] = short(shp.text_frame.text)
            else:
                continue  # decoration: keep it, but the agent does not need to read it
            item["shapes"].append(s)
        cols = describe_columns(slide.shapes._spTree)
        if cols:
            item["columns"] = cols
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            item["notes"] = short(slide.notes_slide.notes_text_frame.text)
        out["slides"].append(item)
    return out


def describe_docx(path):
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(path)
    out = {"format": "word", "headings": [], "stylesUsed": [], "contentControls": [], "tables": [],
           "headers": [], "footers": []}
    styles = []
    for p in doc.paragraphs:
        name = p.style.name if p.style is not None else ""
        if name and name not in styles:
            styles.append(name)
        if name.lower().startswith(("heading", "title")) and p.text.strip():
            out["headings"].append({"style": name, "text": short(p.text, 80)})
    out["stylesUsed"] = styles
    for sdt in doc.element.body.iter(qn("w:sdt")):
        pr = sdt.find(qn("w:sdtPr"))
        tag = pr.find(qn("w:tag")) if pr is not None else None
        alias = pr.find(qn("w:alias")) if pr is not None else None
        text = "".join(t.text or "" for t in sdt.iter(qn("w:t")))
        out["contentControls"].append({"tag": tag.get(qn("w:val")) if tag is not None else None,
                                       "title": alias.get(qn("w:val")) if alias is not None else None,
                                       "text": short(text, 80)})
    for i, t in enumerate(doc.tables, start=1):
        out["tables"].append({"index": i, "rows": len(t.rows), "columns": len(t.columns),
                              "firstRow": [short(c.text, 40) for c in t.rows[0].cells]})
    for s in doc.sections:
        h = " ".join(p.text for p in s.header.paragraphs).strip()
        f = " ".join(p.text for p in s.footer.paragraphs).strip()
        if h and short(h) not in out["headers"]:
            out["headers"].append(short(h))
        if f and short(f) not in out["footers"]:
            out["footers"].append(short(f))
    return out


def readable(path):
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".potx", ".dotx"):
        return path
    tmp = tempfile.mkdtemp()
    atexit.register(shutil.rmtree, tmp, True)  # leave nothing behind in the user's folders
    out = os.path.join(tmp, "t" + (".pptx" if ext == ".potx" else ".docx"))
    subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)), "template_to_doc.py"),
                    path, out], check=True, capture_output=True)
    return out


def summary(path):
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext in (".potx", ".pptx"):
            d = describe_pptx(readable(path))
            kinds = []
            for s in d["slides"]:
                k = [sh.get("kind") for sh in s["shapes"]]
                label = s.get("layout", "")
                if "chart" in k:
                    label += " +chart"
                if "table" in k:
                    label += " +table"
                if s.get("columns"):
                    label += f" +{s['columns']['count']} columns"
                kinds.append(label)
            first = next((sh.get("text") for sh in d["slides"][0]["shapes"] if sh.get("text")), "") if d["slides"] else ""
            return {"file": os.path.basename(path), "format": "powerpoint", "exampleSlides": len(d["slides"]),
                    "layouts": [l["name"] for l in d["layouts"]], "slides": kinds, "firstSlideText": first}
        if ext in (".dotx", ".docx"):
            d = describe_docx(readable(path))
            return {"file": os.path.basename(path), "format": "word", "headings": [h["text"] for h in d["headings"]][:8],
                    "contentControls": [c["title"] or c["tag"] for c in d["contentControls"]], "tables": len(d["tables"]),
                    "headers": d["headers"][:2]}
    except Exception as exc:  # noqa: BLE001
        return {"file": os.path.basename(path), "error": str(exc)}
    return {"file": os.path.basename(path), "error": "not a PowerPoint or Word file"}


def main():
    if len(sys.argv) >= 3 and sys.argv[1] == "--summary":
        json.dump([summary(p) for p in sys.argv[2:]], sys.stdout, indent=1, ensure_ascii=False)
        print()
        return
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    path = sys.argv[1]
    ext = os.path.splitext(path)[1].lower()
    if ext in (".potx", ".dotx"):
        sys.exit("Run template_to_doc.py first and describe the new .pptx/.docx.")
    data = describe_pptx(path) if ext == ".pptx" else describe_docx(path) if ext == ".docx" else None
    if data is None:
        sys.exit("Describe a .pptx or .docx file.")
    json.dump(data, sys.stdout, indent=1, ensure_ascii=False)
    print()


if __name__ == "__main__":
    main()
