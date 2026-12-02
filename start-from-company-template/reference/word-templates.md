# Word templates (.dotx)

A Word template usually brings its styles, header and footer, a cover or title block, and some of:

- **Content controls**: boxes such as Owner, Effective date or Client, often showing "Click or tap
  here to enter text." Fill them by tag or title with `build_doc.py` (`"controls"`). A single
  key fills every matching control in the document body.
- **Example paragraphs**: instructions such as "Describe the purpose of this procedure…". Replace
  them with real text (`"replace"`) or remove them (`"remove"`). Never leave them in.
- **Tables** with a header row and an example row. Fill them (`"tables"`); rows are copied from the
  last row, so formatting carries over. If a table has merged cells, leave it out of the
  table plan to preserve it, or unmerge the cells in a copy of the template.
- **Headings** in the template's heading styles. Keep the structure; replace the example headings.

Rules:

- Keep the template's styles. Do not add direct formatting (colours, fonts, sizes).
- Keep the header, footer and any document number or classification text.
- Fill every content control or say why one is left empty.
- Run `check_document.py --template` at the end: it flags example text left in, empty controls
  and `{{markers}}`.

What the scripts do not do: tracked changes, comments, or changes to an existing signed-off
document. Those need Word itself or OfficeAgent.NET.
