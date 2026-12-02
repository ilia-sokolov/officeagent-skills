"""Add a five-column example slide to a supplied PowerPoint template.

Usage: python tools/make_test_template.py <input.potx> <output.potx>

The extra slide ("Five priorities", five cards with a coral bar, a heading and a short text) lets
tests check that an agent makes a six-column version when the content has six items.
"""
import io
import os
import subprocess
import sys
import tempfile
import zipfile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(ROOT, "start-from-company-template", "scripts")
PURPLE, CORAL, MUTED, WHITE = RGBColor(0x45, 0x22, 0x7A), RGBColor(0xFF, 0x6B, 0x57), RGBColor(0x5A, 0x64, 0x78), RGBColor(0xFF, 0xFF, 0xFF)


def box(slide, kind, x, y, w, h, fill):
    s = slide.shapes.add_shape(kind, Pt(x), Pt(y), Pt(w), Pt(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def text(slide, x, y, w, h, value, size, color, bold=False, name=None):
    t = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = t.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    r = tf.paragraphs[0].add_run()
    r.text = value
    r.font.size, r.font.bold = Pt(size), bold
    r.font.color.rgb = color
    if name:
        t.name = name
    return t


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    source, out = sys.argv[1:]
    with tempfile.TemporaryDirectory() as work:
        deck = os.path.join(work, "deck.pptx")
        subprocess.run(
            [sys.executable, os.path.join(SCRIPTS, "template_to_doc.py"), source, deck],
            check=True,
        )
        prs = Presentation(deck)
    layout = next(l for l in prs.slide_layouts if l.name == "Title Only")
    s = prs.slides.add_slide(layout)
    s.shapes.title.text = "Five priorities for the year"
    examples = [("Grow", "Win two new regional accounts"), ("Serve", "Deliver 95% of orders on time"),
                ("Protect", "Hold gross margin above 33%"), ("Build", "Open the Columbus warehouse"),
                ("Develop", "Train every team lead")]
    left, width, gap = 48, 158.4, 18
    for i, (head, body) in enumerate(examples, start=1):
        x = left + (i - 1) * (width + gap)
        card = box(s, MSO_SHAPE.RECTANGLE, x, 150, width, 250, WHITE)
        card.name = f"Card {i}"
        bar = box(s, MSO_SHAPE.RECTANGLE, x, 150, width, 6, CORAL)
        bar.name = f"Card bar {i}"
        text(s, x + 16, 176, width - 32, 30, head, 20, PURPLE, True, f"Heading {i}")
        text(s, x + 16, 214, width - 32, 120, body, 14, MUTED, False, f"Text {i}")
    package = io.BytesIO()
    prs.save(package)
    with zipfile.ZipFile(package) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
            zout.writestr(item, data)
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
