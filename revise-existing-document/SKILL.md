---
name: revise-existing-document
description: Use when asked to revise, redline, mark up, comment on, fill in or update an existing Word document, PowerPoint deck or Excel workbook and hand the same file back - tracked changes and comments in Word, fields, text, tables and chart data in decks, cells and formulas in workbooks. Keeps the file's styles, numbering, comments, existing tracked changes, charts and formulas, and checks every change before it is written. Not for creating a new file from a template (use start-from-company-template) or for only reading or summarising a file.
---

# Revise an existing document

When someone gives you a contract to redline, a deck to update or a workbook to adjust, they want
**the same file back with only the requested changes**: their styles, numbering, comments,
other people's tracked changes, charts and formulas intact. Extracting the text and writing a new
file loses all of that. Use the `officeagent` Python library, which edits the file itself and
reports every change before it writes.

## Ground rules

- **Change the file only through `officeagent`.** Do not rewrite the document with python-docx,
  python-pptx or openpyxl, do not edit its XML, and do not drive Word, PowerPoint or Excel. If
  officeagent cannot make a change, tell the user instead of working around it.
- **Never overwrite the original.** Save a copy, named after the original with ` (revised)`
  added, for example `Supplier agreement (revised).docx`.
- **Change only what was asked.** Keep every other word, and never accept, reject or resolve
  someone else's tracked change or comment unless the user asked for that.

## 1. Set up

If OfficeAgent MCP tools are available (`open_document`, `edit_document`), use them instead of
this library; they edit the file where it lives.

Otherwise check for the library and install it if needed:

```bash
python -c "import officeagent" 2>/dev/null || pip install officeagent
```

It needs Python 3.10 or later and no Office or .NET; pip installs the engine for the platform.
If the install fails because this environment cannot reach PyPI, stop and tell the user in one
line that this environment cannot download the `officeagent` package, so the file cannot be
edited safely here, and that it works where package installs are allowed or on their own
computer (`pip install officeagent`). Do not fall back to another library.

## 2. Read the document first

```python
import officeagent

doc = officeagent.open("Supplier agreement.docx", track_changes=True, author="Reviewer")
print(doc.format)
print(doc.text)                                     # all paragraphs, in order
for node in doc.nodes:                              # comments, tracked changes, tables, charts...
    if node["kind"] in ("comment", "revision", "table", "chart"):
        print(node["kind"], node["path"], node.get("summary"))
print([slot["tag"] for slot in doc.slots])          # fields: content controls, bookmarks, named shapes
```

- In Word, **read the open comments before editing.** They often say what the edit should be.
- For a workbook, `doc.sheets` lists the sheets and `doc.find("text")` finds cells by value.
- Use the exact wording you read here as the text to find. Never type it from memory.

## 3. Queue the edits

Open Word files with `track_changes=True` and an `author` (the user's name, or the role they
gave, such as "Legal review") so every edit is a tracked change the reviewer can accept or
reject. Decks and workbooks have no tracked changes: open them without it and tell the user the
edits are direct.

| The user wants | Call |
| --- | --- |
| Change wording | `doc.replace("old text", "new text")` |
| Remove wording | `doc.delete("text")` |
| Flag something | `doc.comment("text", "Comment", author="Reviewer")` |
| Add a paragraph | `doc.insert_paragraph_after("text before it", "New paragraph")` |
| Fill a field | `doc.fill("ClientName", "Northwind Traders")` (content control, bookmark or shape name from `doc.slots`) |
| Replace a table's rows | `doc.fill_table(table_path, rows)` (paths from `doc.tables`; the first row is the header) |
| Add table rows | `doc.append_rows(table_path, rows)` |
| Update a chart | `doc.set_chart_data(chart_path, ["Q1", "Q2"], {"Revenue": [10.5, 12.0]})` (keeps type and colours) |
| Change a cell | `doc.set_cell("Inputs", "B2", 25)` or `doc.set_cell("Inputs", "B3", formula="B2*1.2")` |
| Rename everywhere | `doc.replace("Acme Corp", "Acme Ltd", match="all")` |

`reference/operations.md` has more: marking only the words that change, replying to and
resolving comments, and accepting or rejecting tracked changes when the user asks.

Every queued edit is matched against the document as it was opened. If an edit must find text
that an earlier edit adds, call `doc.apply()` between them.

## 4. Check before saving

```python
for change in doc.preview()["changes"]:     # writes nothing
    print(change["verb"], repr(change["before"]), "->", repr(change["after"]), change["warning"] or "")
```

Read every line. If a change is not what the user asked for, rebuild that edit. If the user asked
to see the changes first, show them this list and wait.

## 5. Save a copy

```python
doc.save_as("/mnt/user-data/outputs/Supplier agreement (revised).docx")   # in Claude
doc.close()
```

In ChatGPT save under `/mnt/data/`; on the user's computer, beside the original. `save_as` refuses
a path that exists unless you pass `overwrite=True`.

## When an edit is refused

Nothing is written when an edit is refused, and the error says why. The refused edits stay
queued, so close the document, open it again and queue the corrected edits; resending the same
call fails the same way.

| Error | Do this |
| --- | --- |
| `TargetNotFoundError` | The text is not in the document. Copy the exact wording from `doc.text` or `doc.find(...)`. |
| `AmbiguousTargetError` | The text appears more than once. Use more surrounding text, `match=<index>` from the error, or `match="all"` if the user means every one. |
| `ValidationError` | Read `error.errors`; each names the problem, for example a tracked change asked of a deck. |
| `UnsupportedFileError` | The file is encrypted, macro-enabled, damaged or not .docx/.pptx/.xlsx. Ask for an unprotected .docx, .pptx or .xlsx copy. |
| `AlreadyExistsError` | Pick another output name, or pass `overwrite=True` for your own earlier output. |

## Hand over

Say briefly:

- which file you saved and where;
- each change, one line each, and whether it is a tracked change or a direct edit;
- anything you could not do and why.

## What this cannot do

- **No rendering.** It cannot tell page counts or whether text fits on a page; Word lays the file
  out when it is opened.
- **No formula results.** It writes values and formulas; Excel recalculates when the workbook is
  opened, so do not report new totals as computed.
- **No tracked changes in decks or workbooks.** Only Word has them.
- Old binary files (.doc, .ppt, .xls), encrypted files and macro-enabled files are refused.
