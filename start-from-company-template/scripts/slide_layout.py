"""Find and rebuild repeated columns on a slide (cards, steps, pillars, people).

Used by describe_template.py (to report how many items an example slide holds) and build_deck.py
(to make a version of an example slide with more or fewer items, following its own spacing).

A column is a set of shapes that repeat side by side: the same size and height, at the same
height on the slide, at different horizontal positions. Text boxes and decorations that sit in
the same horizontal band belong to that column.
"""
import copy
import re

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
SHAPE_TAGS = ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")
TOL = 12700 * 3  # 3 pt


def _q(tag):
    pre, local = tag.split(":")
    return "{%s}%s" % (NS[pre], local)


def xfrm(el):
    """(off, ext) elements of a shape's position, or (None, None)."""
    local = el.tag.split("}")[1]
    if local == "graphicFrame":
        x = el.find(_q("p:xfrm"))
    elif local == "grpSp":
        x = el.find(_q("p:grpSpPr") + "/" + _q("a:xfrm"))
    else:
        x = el.find(_q("p:spPr") + "/" + _q("a:xfrm"))
    if x is None:
        return None, None
    return x.find(_q("a:off")), x.find(_q("a:ext"))


def geometry(el):
    off, ext = xfrm(el)
    if off is None or ext is None:
        return None
    return int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))


def set_geometry(el, x, y, cx, cy):
    off, ext = xfrm(el)
    off.set("x", str(int(x)))
    off.set("y", str(int(y)))
    ext.set("cx", str(int(cx)))
    ext.set("cy", str(int(cy)))


def cnvpr(el):
    for c in el.iter(_q("p:cNvPr")):
        return c
    return None


def is_placeholder(el):
    return any(True for _ in el.iter(_q("p:ph")))


def shape_elements(tree):
    return [el for el in tree if el.tag.split("}")[1] in SHAPE_TAGS]


def find_columns(tree):
    """Columns of the slide as lists of shape elements, left to right, or [] if none.

    The anchor is the most frequent repeated size (at least two copies, same top, different left).
    Every other shape whose centre falls inside an anchor's horizontal range, and whose own size
    repeats as often as the anchor, joins that column."""
    items = []
    for el in shape_elements(tree):
        if is_placeholder(el):
            continue
        g = geometry(el)
        if g:
            items.append((el, g))
    groups = {}
    for el, (x, y, cx, cy) in items:
        # Text boxes often size themselves to their text, so their height is not part of the match.
        text_box = any(c.get("txBox") == "1" for c in el.iter(_q("p:cNvSpPr")))
        key = (round(cx / TOL), "text" if text_box else round(cy / TOL), round(y / TOL))
        groups.setdefault(key, []).append((el, (x, y, cx, cy)))
    candidates = [g for g in groups.values() if len(g) >= 2 and len({round(v[1][0] / TOL) for v in g}) == len(g)]
    if not candidates:
        return []
    # The anchor: the widest repeated element among the most frequent counts (cards over labels).
    anchor = max(candidates, key=lambda g: (len(g), g[0][1][2] * g[0][1][3]))
    k = len(anchor)
    anchor = sorted(anchor, key=lambda v: v[1][0])
    ranges = [(g[0], g[0] + g[2]) for _, g in anchor]
    same_count = [g for g in candidates if len(g) == k]
    columns = [[] for _ in range(k)]
    for group in same_count:
        for el, (x, y, cx, cy) in group:
            centre = x + cx / 2
            for i, (lo, hi) in enumerate(ranges):
                if lo - TOL <= centre <= hi + TOL:
                    columns[i].append(el)
                    break
    if any(not c for c in columns):
        return []
    order = {id(el): n for n, el in enumerate(tree)}
    return [sorted(c, key=lambda e: order[id(e)]) for c in columns]


def describe_columns(tree):
    cols = find_columns(tree)
    if not cols:
        return None
    names = [[(cnvpr(el).get("name") if cnvpr(el) is not None else "?") for el in col] for col in cols]
    return {"count": len(cols), "shapesPerColumn": names}


EMU_PT = 12700


def text_width_pt(text, size):
    """Rough rendered width: capitals and digits are wider than lower case, spaces narrower."""
    w = 0.0
    for ch in text:
        w += 0.28 if ch == " " else 0.62 if (ch.isupper() or ch.isdigit()) else 0.5 if not ch.isalpha() else 0.47
    return w * size


def text_height_pt(el, default_size=18.0):
    """Estimated height of a shape's text at its box width, in points (None if it has no text)."""
    body = el.find(_q("p:txBody"))
    g = geometry(el)
    if body is None or g is None:
        return None
    pr = body.find(_q("a:bodyPr"))
    ins = lambda k, d: int(pr.get(k)) / EMU_PT if pr is not None and pr.get(k) is not None else d
    width = g[2] / EMU_PT - ins("lIns", 7.2) - ins("rIns", 7.2)
    total = 0.0
    for p in body.findall(_q("a:p")):
        text = "".join(t.text or "" for t in p.iter(_q("a:t")))
        size, bold = default_size, False
        for rpr in list(p.iter(_q("a:rPr"))) + list(p.iter(_q("a:endParaRPr"))):
            if rpr.get("sz"):
                size = int(rpr.get("sz")) / 100
                bold = rpr.get("b") == "1"
                break
        rendered = text_width_pt(text, size) * (1.1 if bold else 1.0)  # bold glyphs are wider
        lines = max(1, -(-int(rendered) // max(int(width), 1)))
        total += lines * size * 1.3  # typical rendered line height for sans-serif fonts
    return total + ins("tIns", 3.6) + ins("bIns", 3.6)


def reflow_columns(tree, min_gap_pt=4):
    """Inside each column, move text boxes down when the one above needs more room, as the
    template's own spacing would. Returns warnings for content that no longer fits its card."""
    warnings = []
    for i, col in enumerate(find_columns(tree), start=1):
        frame = max(col, key=lambda e: geometry(e)[2] * geometry(e)[3])
        fx, fy, fcx, fcy = geometry(frame)
        texts = sorted((e for e in col if e is not frame and e.find(_q("p:txBody")) is not None),
                       key=lambda e: geometry(e)[1])
        for a, b in zip(texts, texts[1:]):
            need = text_height_pt(a)
            ax, ay, acx, acy = geometry(a)
            if need is None:
                continue
            body_pr = a.find(_q("p:txBody")).find(_q("a:bodyPr"))
            if body_pr is not None and any(c.tag.endswith("spAutoFit") for c in body_pr):
                set_geometry(a, ax, ay, acx, max(acy, need * EMU_PT))
            bottom = ay + need * EMU_PT + min_gap_pt * EMU_PT
            bx, by, bcx, bcy = geometry(b)
            if bottom > by:
                shift = bottom - by
                for later in texts[texts.index(b):]:
                    lx, ly, lcx, lcy = geometry(later)
                    set_geometry(later, lx, ly + shift, lcx, lcy)
        if texts:
            last = texts[-1]
            lx, ly, lcx, lcy = geometry(last)
            need = text_height_pt(last) or lcy / EMU_PT
            if ly + need * EMU_PT > fy + fcy:
                warnings.append(f"column {i}: its text no longer fits inside its card; shorten it")
    return warnings


MIN_TEXT_PT = 12  # narrowed columns never shrink text below this (or below its original size)


def _scale_fonts(el, factor):
    for node in el.iter():
        if node.tag in (_q("a:rPr"), _q("a:endParaRPr"), _q("a:defRPr")) and node.get("sz"):
            original = int(node.get("sz")) / 100
            new = max(original * factor, min(original, MIN_TEXT_PT))
            node.set("sz", str(int(round(new)) * 100))


def _renumber(name, n):
    if re.search(r"\d+$", name or ""):
        return re.sub(r"\d+$", str(n), name)
    return f"{name} {n}"


def rebuild_columns(tree, n, next_id):
    """Replace the slide's columns with n copies of the first one, spread over the same width
    with the same gap, scaling widths and keeping heights. Returns (old count, new names per
    column, next free shape id). Uses two rows when one row would make columns too narrow."""
    cols = find_columns(tree)
    if not cols:
        raise ValueError("this slide has no repeated columns to rebuild")
    k = len(cols)
    anchors = [max(col, key=lambda e: geometry(e)[2] * geometry(e)[3]) for col in cols]
    ag = [geometry(a) for a in anchors]
    width = ag[0][2]
    gap = (ag[1][0] - (ag[0][0] + ag[0][2])) if k > 1 else int(width * 0.12)
    left = min(geometry(e)[0] for col in cols for e in col)
    right = max(geometry(e)[0] + geometry(e)[2] for col in cols for e in col)
    top = min(geometry(e)[1] for col in cols for e in col)
    bottom = max(geometry(e)[1] + geometry(e)[3] for col in cols for e in col)
    span, height = right - left, bottom - top

    per_row, rows = n, 1
    new_w = (span - (per_row - 1) * gap) / per_row
    if new_w < 0.6 * width and n > 3:
        rows = 2
        per_row = -(-n // 2)
        new_w = (span - (per_row - 1) * gap) / per_row
    scale = new_w / width
    model = cols[0]
    model_left = ag[0][0]
    row_shift = height + gap

    position = min(list(tree).index(e) for col in cols for e in col)
    for col in cols:
        for el in col:
            tree.remove(el)
    names, clones = [], []
    for j in range(n):
        r, c = divmod(j, per_row)
        col_names = []
        for el in model:
            new = copy.deepcopy(el)
            x, y, cx, cy = geometry(el)
            set_geometry(new, left + c * (new_w + gap) + (x - model_left) * scale, y + r * row_shift, cx * scale, cy)
            if scale < 1:
                _scale_fonts(new, max(scale, 0.75))
            pr = cnvpr(new)
            if pr is not None:
                pr.set("id", str(next_id))
                next_id += 1
                pr.set("name", _renumber(pr.get("name"), j + 1))
                col_names.append(pr.get("name"))
            clones.append(new)
        names.append(col_names)
    for offset, new in enumerate(clones):
        tree.insert(position + offset, new)
    return k, names, next_id, rows
