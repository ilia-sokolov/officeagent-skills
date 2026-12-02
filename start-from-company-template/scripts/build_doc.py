"""Fill a Word document made from the company template, following a small JSON plan.

Usage: python build_doc.py <document.docx> <plan.json> <output.docx>

<document.docx> is the copy template_to_doc.py made. Everything is optional:

  "controls": {"<content control tag or title>": "text" or ["paragraph", ...], ...}
  "replace":  {"<exact example text in a paragraph>": "new text" or ["paragraph", ...], ...}
  "remove":   ["<exact example paragraph text to delete>", ...]
  "tables":   [{"index": 1, "rows": [["header", ...], ["cell", ...], ...]}, ...]
  "properties": {"title": "...", "subject": "..."}

Text keeps the formatting of the paragraph and run it replaces. Lists of paragraphs repeat the
first paragraph's style. A control key fills all matching controls in the document body.
Tables grow or shrink by copying their last row. Table fills require unmerged cells.
"""
import copy
import json
import sys

from docx import Document
from docx.oxml.ns import qn


def fail(msg):
    sys.exit(f"build_doc: {msg}")


def set_paragraph_text(p_el, text):
    runs = p_el.findall(qn("w:r"))
    for extra in runs[1:]:
        p_el.remove(extra)
    if runs:
        r = runs[0]
        for child in list(r):
            if child.tag != qn("w:rPr"):
                r.remove(child)
    else:
        r = p_el.makeelement(qn("w:r"), {})
        p_el.append(r)
    t = r.makeelement(qn("w:t"), {})
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)


def write_paragraphs(first_p, value):
    paras = value if isinstance(value, list) else str(value).split("\n")
    set_paragraph_text(first_p, paras[0] if paras else "")
    prev = first_p
    for text in paras[1:]:
        new = copy.deepcopy(first_p)
        set_paragraph_text(new, text)
        prev.addnext(new)
        prev = new


def fill_control(doc, key, value):
    filled = False
    for sdt in doc.element.body.iter(qn("w:sdt")):
        pr = sdt.find(qn("w:sdtPr"))
        if pr is None:
            continue
        names = [el.get(qn("w:val")) for el in (pr.find(qn("w:tag")), pr.find(qn("w:alias"))) if el is not None]
        if key not in names:
            continue
        placeholder = pr.find(qn("w:showingPlcHdr"))
        if placeholder is not None:
            pr.remove(placeholder)
        content = sdt.find(qn("w:sdtContent"))
        paras = content.findall(qn("w:p"))
        if paras:
            for extra in paras[1:]:
                content.remove(extra)
            write_paragraphs(paras[0], value)
        else:  # inline control: a run inside a paragraph
            runs = content.findall(qn("w:r"))
            for extra in runs[1:]:
                content.remove(extra)
            text = " ".join(value) if isinstance(value, list) else str(value)
            if runs:
                for t in runs[0].findall(qn("w:t")):
                    runs[0].remove(t)
                t = runs[0].makeelement(qn("w:t"), {})
                t.text = text
                runs[0].append(t)
        filled = True
    return filled


def main():
    if len(sys.argv) != 4:
        sys.exit(__doc__)
    src, plan_path, out = sys.argv[1:]
    plan = json.load(open(plan_path, encoding="utf-8-sig"))  # tolerate a BOM (PowerShell writes one)
    doc = Document(src)

    for key, value in (plan.get("controls") or {}).items():
        if not fill_control(doc, key, value):
            fail(f"no content control with tag or title {key!r}")
    for old, value in (plan.get("replace") or {}).items():
        hits = [p for p in doc.paragraphs if p.text.strip() == old.strip()]
        for cell_p in (p for t in doc.tables for row in t.rows for c in row.cells for p in c.paragraphs):
            if cell_p.text.strip() == old.strip():
                hits.append(cell_p)
        if not hits:
            fail(f"no paragraph reads exactly {old[:60]!r}")
        for p in hits:
            write_paragraphs(p._p, value)
    for old in plan.get("remove") or []:
        for p in [p for p in doc.paragraphs if p.text.strip() == old.strip()]:
            p._p.getparent().remove(p._p)
    for spec in plan.get("tables") or []:
        i = spec["index"]
        if not 1 <= i <= len(doc.tables):
            fail(f"no table {i} (the document has {len(doc.tables)})")
        table = doc.tables[i - 1]
        if table._tbl.xpath(
            "./w:tr/w:tc/w:tcPr/w:gridSpan[@w:val > 1] | "
            "./w:tr/w:tc/w:tcPr/w:hMerge | "
            "./w:tr/w:tc/w:tcPr/w:vMerge"
        ):
            fail(f"table {i} has merged cells. Remove it from the table plan or unmerge "
                 "the cells in a copy of the template.")
        rows = spec["rows"]
        ncols = len(table.columns)
        while len(table.rows) < len(rows):
            table._tbl.append(copy.deepcopy(table.rows[-1]._tr))
        while len(table.rows) > len(rows):
            table._tbl.remove(table.rows[-1]._tr)
        for r, values in enumerate(rows):
            if len(values) != ncols:
                fail(f"table {i} has {ncols} columns; row {r + 1} has {len(values)}")
            for c, value in enumerate(values):
                cell = table.cell(r, c)
                write_paragraphs(cell.paragraphs[0]._p, "" if value is None else str(value))
                for extra in cell.paragraphs[1:]:
                    extra._p.getparent().remove(extra._p)
    for key, value in (plan.get("properties") or {}).items():
        setattr(doc.core_properties, key, value)
    doc.save(out)
    print(f"Saved {out}")


if __name__ == "__main__":
    main()
