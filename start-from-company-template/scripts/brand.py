"""Read a deck's brand: its theme colours and fonts, and the colours and fonts painted on its
masters, layouts and slides.

Used by build_deck.py (new tables and charts follow the brand even when the template's theme is
Office's default and the brand colours are painted on shapes) and check_document.py (colours and
fonts in the finished deck that are not in the template).
"""
import zipfile
from collections import Counter

from lxml import etree

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

# Office's own default accent colours (2007, 2013-2022, 2023+). A template whose theme still has
# one of these has not been branded through its theme.
STOCK_ACCENTS = [
    ("4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"),
    ("4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"),
    ("156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E"),
]
STOCK_FONTS = {"Calibri", "Calibri Light", "Aptos", "Aptos Display", "Aptos Narrow"}
DESIGN_PARTS = ("ppt/slideMasters/", "ppt/slideLayouts/")
CONTENT_PARTS = ("ppt/slides/", "ppt/charts/")


def _parts(path, prefixes):
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.endswith(".xml") and name.startswith(prefixes) and "/_rels/" not in name:
                yield name, etree.fromstring(z.read(name))


def rgb(hexval):
    hexval = hexval.upper()
    return int(hexval[0:2], 16), int(hexval[2:4], 16), int(hexval[4:6], 16)


def is_neutral(hexval):
    """White, black and greys: allowed anywhere, never a brand colour."""
    r, g, b = rgb(hexval)
    return max(r, g, b) - min(r, g, b) < 20


def close(a, b, tol=12):
    return all(abs(x - y) <= tol for x, y in zip(rgb(a), rgb(b)))


def is_tint_of(c, base, tol=0.06):
    """True if c is base mixed with white (a lighter version of the same colour)."""
    shares = []
    for x, y in zip(rgb(c), rgb(base)):
        if y >= 250:
            if abs(x - y) > 8:
                return False
            continue
        shares.append((x - y) / (255 - y))
    return bool(shares) and min(shares) > 0.05 and max(shares) - min(shares) <= tol


def theme(path):
    """{"colors": {"accent1": "FF6B57", ...}, "major": "Segoe UI Semibold", "minor": "Segoe UI"}"""
    out = {"colors": {}, "major": None, "minor": None}
    for _, root in _parts(path, ("ppt/theme/theme1.xml",)):
        scheme = root.find(f".//{A}clrScheme")
        if scheme is not None:
            for slot in scheme:
                srgb = slot.find(f"{A}srgbClr")
                sys_clr = slot.find(f"{A}sysClr")
                value = srgb.get("val") if srgb is not None else (sys_clr.get("lastClr") if sys_clr is not None else None)
                if value:
                    out["colors"][slot.tag.replace(A, "")] = value.upper()
        for kind in ("major", "minor"):
            latin = root.find(f".//{A}{kind}Font/{A}latin")
            if latin is not None:
                out[kind] = latin.get("typeface")
    return out


def _role(el):
    """'text', 'fill' or 'line' for an srgbClr element, from its nearest meaningful ancestor."""
    for anc in el.iterancestors():
        tag = anc.tag
        if tag in (f"{A}rPr", f"{A}defRPr", f"{A}endParaRPr"):
            return "text"
        if tag == f"{A}ln" or tag.startswith(f"{A}ln"):
            return "line"
        if tag in (f"{P}spPr", f"{A}tcPr", f"{P}bgPr", f"{P}bg"):
            return "fill"
    return "other"


def painted(path, prefixes):
    """Counters of the colours set directly (fills, text, lines) and the fonts named directly."""
    fills, texts, lines, fonts = Counter(), Counter(), Counter(), Counter()
    for _, root in _parts(path, prefixes):
        for el in root.iter(f"{A}srgbClr"):
            value = (el.get("val") or "").upper()
            if len(value) != 6:
                continue
            {"text": texts, "fill": fills, "line": lines}.get(_role(el), fills)[value] += 1
        for el in root.iter(f"{A}latin"):
            face = el.get("typeface") or ""
            if face and not face.startswith("+"):
                fonts[face] += 1
    return fills, texts, lines, fonts


def read(path):
    """What new tables and charts should use.

    generic: the theme is Office's default, so theme colours would not look like the brand.
    palette: brand colours to use, strongest first (theme accents, or painted colours if generic).
    font:    a font to name explicitly when the theme's fonts are Office's defaults but the
             template names its own font on its masters and layouts; otherwise None.
    """
    th = theme(path)
    accents = tuple(th["colors"].get(f"accent{i}", "") for i in range(1, 7))
    generic = accents in STOCK_ACCENTS
    fills, texts, _, fonts = painted(path, DESIGN_PARTS + ("ppt/slides/",))
    palette = [c for c, _ in (fills + texts).most_common() if not is_neutral(c)] if generic else []
    if not palette:
        palette = [c for c in accents if c]
    font = None
    if th["minor"] in STOCK_FONTS or th["minor"] is None:
        # The template's body text font, if its master names one instead of using the theme's.
        for _, root in _parts(path, ("ppt/slideMasters/slideMaster1.xml",)):
            latin = root.find(f"{P}txStyles/{P}bodyStyle/{A}lvl1pPr/{A}defRPr/{A}latin")
            face = latin.get("typeface") if latin is not None else ""
            if face and not face.startswith("+") and face not in STOCK_FONTS:
                font = face
    title = next((c for c, _ in texts.most_common() if not is_neutral(c)), None)
    body_pt = 18.0
    for _, root in _parts(path, ("ppt/slideMasters/slideMaster1.xml",)):
        rpr = root.find(f"{P}txStyles/{P}bodyStyle/{A}lvl1pPr/{A}defRPr")
        if rpr is not None and rpr.get("sz"):
            body_pt = int(rpr.get("sz")) / 100
    return {"generic": generic and bool(palette) and palette[0] not in accents,
            "palette": palette, "font": font, "title": title, "bodyPt": body_pt, "theme": th}


def tint(hexval, share):
    """The colour mixed with white: share 0 is the colour, 1 is white."""
    return "".join(f"{int(c + (255 - c) * share):02X}" for c in rgb(hexval))


def colours_for(palette, n):
    """n distinct colours from the palette, adding lighter tints when it has fewer than n."""
    out = list(palette)
    share = 0.45
    while len(out) < n and palette:
        out += [tint(c, share) for c in palette]
        share = (share + 1) / 2
    return out[:n]


def allowed(path):
    """Colours and fonts the template uses anywhere: its theme plus everything painted."""
    th = theme(path)
    fills, texts, lines, fonts = painted(path, DESIGN_PARTS + CONTENT_PARTS)
    colours = set(th["colors"].values()) | set(fills) | set(texts) | set(lines)
    faces = {f for f in (th["major"], th["minor"]) if f} | set(fonts)
    return colours, faces
