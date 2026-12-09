---
name: start-from-company-template
description: Use whenever you are asked to create a PowerPoint deck or a Word document (a review, proposal, report, briefing, procedure, letter, plan). Finds the company template that fits the work and builds the new file from it, reusing the template's example slides, layouts and fields and extending them where the content needs it, instead of starting from a blank file or inventing a design. If there is no template and the user did not ask for one, it steps aside.
---

# Start from the company template

People start a new deck or document from their company template, not from a blank page. Do the
same. A blank-file document in your own colours and fonts is the wrong result even when the
content is right: someone then has to move it into the template by hand.

## Ground rules

- **Use only this skill's scripts to create and change the file.** Do not drive Word, PowerPoint
  or Excel (COM, AppleScript, VBA, Office scripts), do not edit the file's XML by hand, and do not
  write your own code to draw or restyle slides. If the scripts cannot do something, say so to the
  user instead of working around them. Reading the user's inputs (a workbook, notes, a PDF) with
  ordinary libraries is fine.
- **Never change the template.** Work on the copy `template_to_doc.py` makes.
- **Keep the facts exact.** Every figure on a slide must come from the user's material.

The scripts are in this skill's `scripts/` folder and need `python-pptx` and `python-docx`
(`pip install python-pptx python-docx` if missing). Each script's first lines describe its input.

## 1. Find the template that fits the work

Collect candidates, stopping at the first source that has any:

1. **Attached files**: .potx/.dotx the user attached, or a .pptx/.docx they call their template.
2. **OfficeAgent.NET**, if its tools are available (`find_templates`, `create_document`): use them
   instead of these scripts. Its templates are read-only and its edits are validated.
3. **Microsoft 365, SharePoint or OneDrive tools**, if you have them: search for .potx/.dotx
   (and .pptx/.docx with "template" in the name), preferring the organisation's template
   library. If the tools can save the file itself into your workspace, do that. Claude's
   Microsoft 365 connector cannot: it finds templates but returns only their text, or nothing for
   .potx/.dotx. Then tell the user in one line which template you found and its link, and ask
   them to download it and attach it here. Do not build from the text or start without it.
4. **This computer**, if you run on the user's machine: `python scripts/find_templates.py`
   (add `--search <folder>` for an upload folder). It reads Office's own template settings,
   folders, and Office's list of the organisation's SharePoint templates. A candidate with a
   `url` and no `path` is in SharePoint only and cannot be opened from here: choose by its name
   and format, then ask the user in one line to save that template (link) into your work folder,
   or to click **Sync** on its SharePoint library once so it is always found as a local folder.

Then choose: `python scripts/describe_template.py --summary <candidate> [<candidate> ...]` prints
one line per template (format, example slides, layouts, fields). Pick the one that matches the
work: the right format first (a deck needs a PowerPoint template), then the purpose its name and
example slides show (a board or business review template for a quarterly review, not a training
or event template), then organisation over workgroup over personal. Ask the user in one line only
if two fit equally well.

If you find no template:

- **The user asked for their template** ("our company template", "the usual template", "our
  brand"): ask them in one line to attach it, and say that without it the result will not match
  their brand. Do not build until they answer.
- **The user did not mention a template, or says they have none:** this skill does not apply.
  Make the file the way you normally would, and add one line to the hand-over: attaching their
  company template next time puts the file in their brand.

Never pass off a file without the template as one built on it.

If the user points to an earlier file ("like last quarter's deck"), use it for content and
structure only, and still build on the template. If that file is not on the current template
(other colours, fonts or logo), say so in the hand-over.

## 2. Copy it

`python scripts/template_to_doc.py "<template>" "<work folder>/<name>.pptx"` (or `.docx`). Name
the file after its content, for example `Q3 business review.pptx`.

## 3. Analyse the template and plan what to reuse and what to create

`python scripts/describe_template.py "<copy>"` lists the layouts and each example slide: its
shapes, charts (type, series), tables (rows, columns) and repeated **columns** (how many cards,
steps or pillars it holds, and the shape names of each column).

First break the brief into pieces of content and note each one's shape: "3 headline figures",
"plan vs actual for 4 regions", "6 priorities", "a 7-row table", "3 decisions". Then match each
piece to the example slide made for that kind of content (see `reference/picking-slides.md`):

| The piece is | Reuse |
| --- | --- |
| a few headline figures | the big-number / card slide |
| a comparison over categories or time | the chart slide (set its data, keep its type and colours) |
| items side by side (priorities, steps, options) | the slide with that many columns |
| detailed rows | the table slide |
| a list of asks or points | a title-and-body layout |

When the content does not match the example's capacity, **extend the example rather than design
a new slide**:

- **More or fewer columns** than the example holds (6 priorities, an example with 5 columns):
  reuse that example with `"columns": 6`. `build_deck.py` copies its first column six times over
  the same width and gap, scales the text with the narrower columns, keeps the template's styling,
  and names the shapes `Heading 1`...`Heading 6`. Above about 6, split the content over two slides.
- **More table rows** than fit: a table slide holds about 6-7 rows. Split it over two slides, or
  keep only the rows the message needs.
- **No example for this kind of content**: put it on one of the template's layouts (`"layout"`,
  usually the title-and-content one). Rows of figures go in `"addTable"`, a series in `"addChart"`
  (column, bar, line, pie, stacked). Both take the place of the content placeholder and use the
  template's own theme colours and fonts. A list goes in the body placeholder as short bullets.
  Never draw a chart or table from shapes or text boxes.

**A template with layouts only** (no example slides, which is common) is built from its layouts:
the title layout to open, a section header between parts, title-and-content for bullets, a table
(`addTable`) or a chart (`addChart`), two-content or comparison for two things side by side. Items
side by side (six priorities) become a table with one row per item, or short bullets; there are
no cards to extend, so do not draw them. Fill layout slides with `"title"`, `"subtitle"` and
`"body"`.

Use each example only for what it is made for:

- **Number cards are for figures.** Do not put words ("6 weeks late", "Approve hires") or a count
  of items in a big-number box to fill a slide. Decisions, asks and next steps go on a title-and-
  body layout as short bullets.
- **A series over categories or stages is a chart.** Plan vs actual by region, pipeline by stage,
  a trend by month: use the chart example (or `"addChart"` for another chart type), not three
  number cards. Add `"dataLabels": true` when the reader needs the exact values.
- **Several measures against plan is a table.** A scorecard (measure, plan, actual, status) or a
  list of customers with figures reads best as rows: the table example, or `"addTable"`.
- **Fill every part of a column or card.** A column has a heading and a supporting line: give
  each the figure, owner or action behind it ("Hire two account managers by January"), not a
  heading alone.
- **The slide count is a guide.** "Around 8 slides" means fewer or more when the content needs it.
  Never add a slide without a new message (a closing "outlook" that repeats earlier slides).

## 4. Write the text: clear, brief, effective

Read `reference/writing.md`. In short: each title states the slide's one message in at most 10
words; labels and column text are a few words; figures carry their unit and comparison ("$12.3m,
2.3% under plan"); no filler, no repeating the title in the body. Shorter text, not smaller
fonts, is how you make things fit.

## 5. Build it and check it

**PowerPoint:** write a plan (JSON) and run
`python scripts/build_deck.py "<copy>.pptx" plan.json "<output>.pptx"`.
The plan lists the finished slides in order; every example slide you do not list is removed.
Each entry reuses an example (`"from": <index>`, optionally `"columns": n`) or adds a layout
(`"layout": "<name>"`), then sets `texts` (by shape name, `id:<n>` or `title`), a `table`,
`chart` data (with `"dataLabels"`), `addTable` / `addChart` for content without an example, and
`notes`. Copied chart slides get their own charts. The script's first lines show every option.

**Word:** write a plan and run `python scripts/build_doc.py "<copy>.docx" plan.json "<output>.docx"`
to fill content controls, replace the example paragraphs, fill tables and remove what is not used.
See `reference/word-templates.md` for repeated controls and tables with merged cells.

Then always run `python scripts/check_document.py "<output>" --template "<template>" --render pages`.
Fix every ERROR. For each WARN, fix it (shorter text, fewer rows, another example slide) and run
the build and the check again, or tell the user what is left. A colour or font "not in the
template" means something was restyled by hand: rebuild that slide from an example or with
`addTable`/`addChart`. "Markdown left in" means `**` or `##` will show as typed characters: write
plain text, and in Word use the template's heading styles. If `--render` produced page images,
look at them.

## Hand over

Save the file where the user can download it (in Claude: `/mnt/user-data/outputs/`). Then say,
briefly:

- which template you used and why it fits;
- what is on each slide or section, one line each, including anything you extended (for
  example "priorities slide extended from 5 to 6 columns");
- what to check before sending: figures you could not confirm, any WARN left, and that you could
  not see the rendered pages if `--render` was unavailable.

## What this skill does not do

It creates new files from a template. It does not edit an existing document with tracked changes
or update a template. For revising an existing file, use the `revise-existing-document` skill if
it is installed. Otherwise OfficeAgent.NET (https://github.com/ilia-sokolov/OfficeAgent.NET) does
it: mention it only when it is asked for.
