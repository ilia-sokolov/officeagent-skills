"""Check a finished deck or document before handing it over.

Usage: python check_document.py <output.pptx|output.docx> [--template <template or its copy>] [--render DIR]

Reports ERROR (fix before handing over) and WARN (look, and fix or mention to the user):
- PowerPoint: charts shared between slides (PowerPoint refuses such a deck), example text from the
  template left in, empty placeholders, text likely to run past its box or off the slide, tables
  likely to run off the slide, and colours or fonts the template does not use.
- Word: example text from the template left in, unfilled content controls, leftover {{markers}},
  headings typed as bold text instead of the template's heading styles, and fonts or colours the
  template does not use.
- Both: Markdown left in the text (**bold**, ## headings), which Office shows as typed characters.
With --render, and LibreOffice installed, it also renders every page to PNG in DIR so you can look.
Exit code 1 when there is an ERROR.
"""
import argparse
import atexit
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import defaultdict

GENERIC = ("click to add", "lorem ipsum", "click or tap here to enter text", "presentation title",
           "presenter name", "your text here", "add a title", "insert text")
problems = []


def report(level, where, msg):
    problems.append(level)
    print(f"{level:5} {where}: {msg}")


def template_copy(path):
    """A readable .pptx/.docx for a template path (python-pptx and python-docx refuse .potx/.dotx)."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".potx", ".dotx"):
        return path
    here = os.path.dirname(os.path.abspath(__file__))
    tmp = tempfile.mkdtemp()
    atexit.register(shutil.rmtree, tmp, True)  # leave nothing behind in the user's folders
    out = os.path.join(tmp, "template" + (".pptx" if ext == ".potx" else ".docx"))
    subprocess.run([sys.executable, "-I", os.path.join(here, "template_to_doc.py"), path, out],
                   check=True, capture_output=True)
    return out


def norm(text):
    return " ".join((text or "").split()).lower()


MARKDOWN = re.compile(r"(^\s{0,3}#{1,6}\s+\S)|(\*\*[^*\n]+\*\*)|(^\s*```)|(__[^_\n]+__)", re.M)


def markdown_in(text):
    text = text or ""
    m = MARKDOWN.search(text)
    if not m:
        return None
    start = text.rfind("\n", 0, m.start()) + 1
    end = text.find("\n", m.end())
    return text[start:end if end >= 0 else len(text)].strip()  # the whole line, for the report


def off_brand(used, allowed_colours, allowed_fonts):
    """Colours (not greys) and fonts in `used` {value: [where, ...]} that the template does not use."""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import brand
    colours = {c: w for c, w in used["colours"].items()
               if not brand.is_neutral(c)
               and not any(brand.close(c, a) or brand.is_tint_of(c, a) for a in allowed_colours)}
    fonts = {f: w for f, w in used["fonts"].items() if f not in allowed_fonts}
    return colours, fonts


def _names(where):
    names = sorted(set(where))
    return ", ".join(f"'{n}'" for n in names[:3]) + (f" and {len(names) - 3} more" if len(names) > 3 else "")


# ---------------------------------------------------------------- PowerPoint

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
CHAR_WIDTH = 0.47  # average glyph width as a share of the font size, for typical sans-serif text


def _size_in(element, level=1):
    """The first font size (pt) set in an element's list style or first paragraph, if any."""
    if element is None:
        return None
    for path in (f".//{A}lstStyle/{A}lvl{level}pPr/{A}defRPr", f".//{A}p/{A}pPr/{A}defRPr",
                 f".//{A}p/{A}r/{A}rPr", f".//{A}p/{A}endParaRPr"):
        for el in element.iterfind(path):
            if el.get("sz"):
                return int(el.get("sz")) / 100
    return None


def font_pt(shape, run, para, slide):
    """The size PowerPoint will use: the run, then the paragraph, then the layout and master
    placeholder the shape inherits from, then the master's title or body style."""
    for f in (run.font if run is not None else None, para.font):
        if f is not None and f.size is not None:
            return f.size.pt
    if shape.is_placeholder:
        ptype = str(shape.placeholder_format.type).split(".")[-1].split(" ")[0]
        idx = shape.placeholder_format.idx
        layout = slide.slide_layout
        for holder_set in (layout.placeholders, layout.slide_master.placeholders):
            for ph in holder_set:
                same = ph.placeholder_format.idx == idx or (
                    str(ph.placeholder_format.type).split(".")[-1].split(" ")[0] == ptype and ptype in ("TITLE", "CENTER_TITLE"))
                if same:
                    size = _size_in(ph._element)
                    if size:
                        return size
        styles = layout.slide_master._element.find(f"{P}txStyles")
        if styles is not None:
            key = "titleStyle" if ptype in ("TITLE", "CENTER_TITLE") else "bodyStyle"
            node = styles.find(f"{P}{key}/{A}lvl1pPr/{A}defRPr")
            if node is not None and node.get("sz"):
                return int(node.get("sz")) / 100
        return 32.0 if ptype in ("TITLE", "CENTER_TITLE") else 18.0
    return 18.0


def text_width_pt(text, size):
    """Rough rendered width: capitals and digits are wider than lower case, spaces narrower."""
    w = 0.0
    for ch in text:
        w += 0.28 if ch == " " else 0.62 if (ch.isupper() or ch.isdigit()) else 0.5 if not ch.isalpha() else CHAR_WIDTH
    return w * size


def line_estimate(shape, width_pt, slide):
    """(estimated lines, lines that fit) for a text box."""
    lines, size_max = 0, 0.0
    for para in shape.text_frame.paragraphs:
        text = "".join(r.text for r in para.runs) or para.text
        size = font_pt(shape, para.runs[0] if para.runs else None, para, slide)
        size_max = max(size_max, size)
        lines += max(1, math.ceil(text_width_pt(text, size) / max(width_pt, 1)))
    return lines, size_max


def insets_pt(body):
    get = lambda k, d: int(body.get(k)) / 12700 if body is not None and body.get(k) is not None else d
    return get("lIns", 7.2) + get("rIns", 7.2), get("tIns", 3.6) + get("bIns", 3.6)


def check_pptx(path, template):
    from pptx import Presentation
    from pptx.util import Emu

    try:
        prs = Presentation(path)
    except Exception as exc:  # noqa: BLE001 - any failure to open is the finding
        report("ERROR", "file", f"cannot be opened: {exc}")
        return
    slide_h = Emu(prs.slide_height).pt

    # Charts shared between slides: PowerPoint refuses the whole deck.
    users = defaultdict(list)
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.startswith("ppt/slides/_rels/") and name.endswith(".rels"):
                xml = z.read(name).decode("utf-8", "replace")
                for target in re.findall(r'Target="([^"]*charts/chart\d+\.xml)"', xml):
                    users[os.path.basename(target)].append(os.path.basename(name)[:-5])
    for chart, slides in users.items():
        if len(slides) > 1:
            report("ERROR", ", ".join(slides), f"share {chart}; PowerPoint will refuse the deck. Rebuild with build_deck.py.")

    examples = set()
    if template:
        try:
            for s in Presentation(template_copy(template)).slides:
                for shp in s.shapes:
                    if shp.has_text_frame and len(norm(shp.text_frame.text)) > 3:
                        examples.add(norm(shp.text_frame.text))
        except Exception as exc:  # noqa: BLE001
            report("WARN", "template", f"could not be read for comparison: {exc}")

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from slide_layout import geometry, text_height_pt, text_width_pt

    # Colours and fonts the template does not use: a sign the deck was restyled by hand.
    if template:
        allowed_colours = None
        try:
            import brand
            allowed_colours, allowed_fonts = brand.allowed(template_copy(template))
        except Exception as exc:  # noqa: BLE001
            report("WARN", "template", f"colours and fonts could not be read: {exc}")
        if allowed_colours is not None:
            for i, slide in enumerate(prs.slides, start=1):
                used = {"colours": defaultdict(list), "fonts": defaultdict(list)}
                for shp in slide.shapes:
                    elements = [shp._element]
                    if getattr(shp, "has_chart", False) and shp.has_chart:
                        elements.append(shp.chart._chartSpace)
                    for el in elements:
                        for c in el.iter(A + "srgbClr"):
                            if c.get("val"):
                                used["colours"][c.get("val").upper()].append(shp.name)
                        for f in el.iter(A + "latin"):
                            face = f.get("typeface") or ""
                            if face and not face.startswith("+"):
                                used["fonts"][face].append(shp.name)
                colours, fonts = off_brand(used, allowed_colours, allowed_fonts)
                for c, where in colours.items():
                    report("WARN", f"slide {i}", f"colour #{c} is not in the template (in {_names(where)}); "
                           "use the template's own slides, or addTable/addChart")
                for f, where in fonts.items():
                    report("WARN", f"slide {i}", f"font '{f}' is not in the template (in {_names(where)})")

    for i, slide in enumerate(prs.slides, start=1):
        where = f"slide {i}"
        # Text boxes that grow with their text: do they run into the shape below?
        boxes = []
        for shp in slide.shapes:
            if shp.has_text_frame and shp.text_frame.text.strip() and not shp.is_placeholder:
                g = geometry(shp._element)
                h = text_height_pt(shp._element)
                if g and h:
                    boxes.append((shp, g, h))
        for shp, (x, y, cx, cy), h in boxes:
            grown = y + max(cy, h * 12700)
            for other, (ox, oy, ocx, ocy), _ in boxes:
                if other is shp or oy <= y:
                    continue
                if ox < x + cx and x < ox + ocx and grown > oy + 2 * 12700:
                    report("WARN", where, f"text in '{shp.name}' probably runs into '{other.name}' below it; shorten it")
                    break
            # A single word or figure wider than its box breaks in the middle ("$12.3" / "m").
            size = None
            for p in shp.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size is not None:
                        size = r.font.size.pt
                        break
            size = size or 18.0
            widest = max((w for w in shp.text_frame.text.split()), key=lambda w: text_width_pt(w, size), default="")
            body_pr = shp.text_frame._txBody.bodyPr
            side = sum(int(body_pr.get(k)) / 12700 if body_pr is not None and body_pr.get(k) else 7.2 for k in ("lIns", "rIns"))
            if widest and text_width_pt(widest, size) > cx / 12700 - side:
                report("WARN", where, f"'{widest}' in '{shp.name}' is wider than its box and will break across lines")
        for shp in slide.shapes:
            texts = [shp.text_frame.text] if shp.has_text_frame else []
            if getattr(shp, "has_table", False) and shp.has_table:
                texts += [cell.text_frame.text for row in shp.table.rows for cell in row.cells]
            for t in texts:
                md = markdown_in(t)
                if md:
                    report("WARN", where, f"Markdown left in '{shp.name}': \"{md[:40]}\" shows as typed characters; write plain text")
                    break
            if shp.has_text_frame:
                text = norm(shp.text_frame.text)
                if shp.is_placeholder and not text:
                    report("WARN", where, f"empty placeholder '{shp.name}' (shows a prompt in PowerPoint; fill or delete it)")
                # One-word labels ("TAKEAWAY", "Owner") are meant to stay; flag longer example text.
                if text and len(text.split()) > 1 and (text in examples or any(g in text for g in GENERIC)):
                    report("WARN", where, f"example text left in '{shp.name}': \"{shp.text_frame.text.strip()[:60]}\"")
                if text and shp.width and shp.height:
                    body = shp.text_frame._txBody.bodyPr
                    autofit = body is not None and any(c.tag.endswith(("normAutofit", "spAutoFit")) for c in body)
                    side, vert = insets_pt(body)
                    lines, size = line_estimate(shp, Emu(shp.width).pt - side, slide)
                    have = Emu(shp.height).pt
                    fit = max(1, int((have - vert) / (size * 1.2) + 0.15))
                    need = lines * size * 1.2 + vert
                    top = Emu(shp.top).pt if shp.top is not None else 0
                    if not autofit and lines > fit:
                        report("WARN", where, f"text in '{shp.name}' probably wraps to {lines} lines where {fit} fit")
                    if lines > 1 and top + max(need, have) > slide_h + 2:
                        report("WARN", where, f"'{shp.name}' probably runs off the bottom of the slide")
            if shp.has_table:
                top = Emu(shp.top).pt if shp.top is not None else 0
                height = 0.0
                for row in shp.table.rows:
                    lines = 1
                    for ci, cell in enumerate(row.cells):
                        col_w = Emu(shp.table.columns[ci].width).pt - 14.4
                        size = 14.0
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.font.size is not None:
                                    size = r.font.size.pt
                        per_line = max(1, int(col_w / (size * 0.5)))
                        lines = max(lines, sum(max(1, math.ceil(len(p.text) / per_line)) for p in cell.text_frame.paragraphs))
                    height += max(Emu(row.height).pt, lines * size * 1.2 + 7.2)
                if top + height > slide_h - 4:
                    report("WARN", where, f"table '{shp.name}' ({len(shp.table.rows)} rows) probably runs off the slide; split it or cut rows")


# ---------------------------------------------------------------- Word

def check_docx(path, template):
    from docx import Document
    from docx.oxml.ns import qn

    try:
        doc = Document(path)
    except Exception as exc:  # noqa: BLE001
        report("ERROR", "file", f"cannot be opened: {exc}")
        return
    examples = set()
    if template:
        try:
            for p in Document(template_copy(template)).paragraphs:
                if len(norm(p.text)) > 12:
                    examples.add(norm(p.text))
        except Exception as exc:  # noqa: BLE001
            report("WARN", "template", f"could not be read for comparison: {exc}")
    heading_styled, fake_headings, body = 0, [], 0
    paras = doc.paragraphs
    for i, p in enumerate(paras, start=1):
        t = norm(p.text)
        if not t:
            continue
        style = (p.style.name if p.style is not None else "") or ""
        if style.startswith(("Heading", "Title")):
            heading_styled += 1
        else:
            body += 1
            runs = [r for r in p.runs if r.text.strip()]
            nxt = next((q for q in paras[i:] if q.text.strip()), None)
            if runs and all(r.bold for r in runs) and len(t.split()) <= 8 and nxt is not None \
                    and len(nxt.text.split()) > len(t.split()):
                fake_headings.append(p.text.strip())
        md = markdown_in(p.text)
        if md:
            report("WARN", f"paragraph {i}", f"Markdown left in: \"{md[:40]}\" shows as typed characters; use the template's styles")
        if t in examples:
            report("WARN", f"paragraph {i}", f"example text from the template left in: \"{p.text.strip()[:60]}\"")
        if "{{" in p.text or any(g in t for g in GENERIC):
            report("WARN", f"paragraph {i}", f"placeholder text left in: \"{p.text.strip()[:60]}\"")
    if fake_headings:
        report("WARN", "headings", f"{len(fake_headings)} bold paragraph(s) look like headings but use a body style "
               f"(\"{fake_headings[0][:40]}\"); apply the template's Heading styles so they keep its look and the navigation pane")
    elif body >= 8 and not heading_styled:
        report("WARN", "headings", "no paragraph uses a Heading style; use the template's Heading 1/2 for section titles")
    if template:
        try:
            allowed_c, allowed_f = docx_brand(template_copy(template))
            used = {"colours": defaultdict(list), "fonts": defaultdict(list)}
            for n, p in enumerate(paras, start=1):
                for r in p.runs:
                    rpr = r._element.rPr
                    if rpr is None:
                        continue
                    color = rpr.find(qn("w:color"))
                    if color is not None and (color.get(qn("w:val")) or "auto") != "auto":
                        used["colours"][color.get(qn("w:val")).upper()].append(f"paragraph {n}")
                    fonts = rpr.find(qn("w:rFonts"))
                    if fonts is not None and fonts.get(qn("w:ascii")):
                        used["fonts"][fonts.get(qn("w:ascii"))].append(f"paragraph {n}")
            colours, faces = off_brand(used, allowed_c, allowed_f)
            for c, where in colours.items():
                report("WARN", "document", f"colour #{c} is not in the template (in {_names(where)})")
            for f, where in faces.items():
                report("WARN", "document", f"font '{f}' is not in the template (in {_names(where)}); use the template's styles")
        except Exception as exc:  # noqa: BLE001
            report("WARN", "template", f"colours and fonts could not be compared: {exc}")
    for sdt in doc.element.body.iter(qn("w:sdt")):
        pr = sdt.find(qn("w:sdtPr"))
        if pr is not None and pr.find(qn("w:showingPlcHdr")) is not None:
            tag = pr.find(qn("w:tag"))
            alias = pr.find(qn("w:alias"))
            label = (alias.get(qn("w:val")) if alias is not None else None) or (tag.get(qn("w:val")) if tag is not None else "?")
            report("WARN", "content control", f"'{label}' is still empty")


def docx_brand(path):
    """Colours and fonts a Word template uses anywhere: its theme, styles, body, headers, footers."""
    colours, fonts = set(), set()
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.endswith(".xml") or not name.startswith("word/"):
                continue
            xml = z.read(name).decode("utf-8", "replace")
            colours |= {v.upper() for v in re.findall(r'(?:w:color w:val|srgbClr val|w:fill)="([0-9A-Fa-f]{6})"', xml)}
            fonts |= set(re.findall(r'w:ascii="([^"]+)"', xml)) | set(re.findall(r'<a:latin typeface="([^"+][^"]*)"', xml))
    return colours, fonts


def render(path, out_dir):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("INFO  render: LibreOffice is not available here. Ask the user to open the file once in Office before sending.")
        return
    os.makedirs(out_dir, exist_ok=True)
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, path],
                   capture_output=True, timeout=180)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    if not os.path.exists(pdf):
        print("INFO  render: LibreOffice could not convert the file.")
        return
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-png", "-r", "60", pdf, os.path.join(out_dir, "page")], capture_output=True, timeout=180)
        print(f"INFO  render: pages saved as PNG in {out_dir}; look at each one for text that is cut off or overlapping.")
    else:
        print(f"INFO  render: saved {pdf}; look at each page for text that is cut off or overlapping.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("output")
    ap.add_argument("--template")
    ap.add_argument("--render", metavar="DIR")
    args = ap.parse_args()
    ext = os.path.splitext(args.output)[1].lower()
    if ext == ".pptx":
        check_pptx(args.output, args.template)
    elif ext == ".docx":
        check_docx(args.output, args.template)
    else:
        sys.exit("Check a .pptx or .docx file.")
    if args.render:
        render(args.output, args.render)
    if not problems:
        print("OK    no problems found by the checks (they cannot see the rendered page: still look if you can).")
    sys.exit(1 if "ERROR" in problems else 0)


if __name__ == "__main__":
    main()
