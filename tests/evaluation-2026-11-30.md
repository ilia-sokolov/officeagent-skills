# Evaluation, 2026-11-30: start-from-company-template with Claude and Codex

## Set-up

- **Brief** (the same for both agents): an ~8-slide Q3 business review from a results workbook and the
  CEO's notes, including "one slide with our six Q4 priorities side by side".
- **Attached files:** five, including three templates to choose from:
  - `Fernhill board deck.potx`, built for the evaluation by passing the original Fernhill template to
    `tools/make_test_template.py` and adding an example slide with **five** priority columns.
  - `Fernhill training template.potx`, a different-purpose deck.
  - `Fernhill procedure.dotx`, a Word template.
  - The results workbook and the CEO's notes.
- **Prompt:** points to the skill folder, the upload folder and Python. It does **not** mention Office
  automation; that rule is in `SKILL.md` only.
- **Agents:**
  - Claude Sonnet 5.5 at medium effort, as a Claude Code subagent.
  - Codex CLI 0.167 with `gpt-6.1-terra` at medium reasoning, `workspace-write` sandbox. "terra 6.2"
    does not exist; 6.1-terra was chosen.
- **Checks afterwards:**
  - the full tool log of each run, searched for Word/PowerPoint/Excel automation (`ComObject`,
    `win32com`, `*.Application`, `osascript`) and for use of the skill's scripts;
  - the deck opened and exported by desktop PowerPoint;
  - chart data compared with the workbook.

## Round 1

| | Sonnet 5.5 | Codex gpt-6.1-terra |
| --- | --- | --- |
| Template chosen | Board deck, with the reason given | Board deck |
| Six priorities | Five-column example extended to six | Same |
| Office automation | None; only the skill's scripts | None; only the skill's scripts |
| Charts | Regions and pipeline, data correct | Regions only, data correct |
| Weak points | None significant | Five of eight slides on number cards, including non-figures ("6 weeks", "2"). A filler last slide. First build failed: its PowerShell-written plan had a UTF-8 BOM |

Codex's first two attempts never ran. Its Windows sandbox refused a working folder inside the system
temp directory ("cannot enforce split writable root sets"). Moved to `C:\temp\...`, it ran. In the
failed attempt it read the skill and declined to work around the failure, as `SKILL.md` asks.

**Fixes after round 1:**
- The builders accept a plan with a BOM.
- Narrowed columns keep text at 12 pt or more.
- `SKILL.md`: number cards are for figures only; a series is a chart; the slide count is a guide,
  with no filler.
- `writing.md`: every slide earns its place.
- The scripts delete their temporary folders.

## Round 2 (same brief, fresh folders)

| | Sonnet 5.5 | Codex gpt-6.1-terra |
| --- | --- | --- |
| Template chosen | Board deck | Board deck |
| Slides | 7: title, numbers, region chart, margin bullets, delivery bullets, pipeline chart, six priorities. Dropped a separate asks slide as a repeat of the priorities and said so | 7: title, numbers, region chart, delivery bullets, pipeline chart, six priorities, decisions bullets |
| Six priorities | Extended five to six columns | Extended five to six columns |
| Office automation | None | None |
| Build errors | None | None |
| Chart data | Correct | Correct |
| Text | Message titles; labels with unit and comparison | Same; one-word column headings in both |

Both decks open in desktop PowerPoint and stay on the template throughout.

## Baseline: the same brief without the skill

Same attachments (three templates), no skill line in the prompt.

| | Sonnet 5.5 | Codex gpt-6.1-terra |
| --- | --- | --- |
| Template chosen | Board deck | Board deck |
| How it built the deck | Its own python-pptx script on the template's layouts | Its own python-pptx script on the "Title Only" layout |
| Looks like the template | Yes, by imitation: the template's purple, coral and teal set by hand | Partly: template background, but its own green palette, Aptos font and rounded cards; its footer text overlaps the template's logo |
| Charts | Three real charts with data labels; one with a category bug ("1, Q3 plan, Q3 actual") and an axis starting at 88% | None real: a bar chart drawn from rectangles, no data behind it |
| Six priorities | Drawn by hand in template colours, with a supporting line each | Drawn by hand in its own style |
| Tables | Scorecard and customers, drawn in template colours | None |
| Office automation | None | None |
| Time | About 3 minutes, 13 tool calls (with the skill: about 45 s, 8) | About 2 minutes |

**What this showed:** with every template attached and named "Fernhill…", finding the template
is trivial, so this round flatters the baseline. Without the skill, the result depends on the agent:
Sonnet imitated the template well, Codex did not. The skill made both consistent, but its rule
"do not draw a chart or table the template lacks" cost Sonnet the scorecard table it built unaided,
and its number cards and charts were plainer (no data labels, empty space).

**Changes after the baseline:**
- `build_deck.py`: `addTable` and `addChart` put a real table or chart on a layout, styled from
  the template's theme colours, fonts and example chart text; `"dataLabels": true` on any chart;
  bar and column charts start at zero.
- `SKILL.md` and `picking-slides.md`: a scorecard is a table; a chart type the template lacks uses
  `addChart`; never draw charts or tables from shapes; every column gets a heading and a supporting
  line.
- `writing.md`: a column's supporting line carries the figure, owner or date.

## Round 3: no template attached

The same brief plus "It's for leadership, so use our usual company template". Only the workbook
and the notes were attached. The three templates were put only in Office's personal templates
folder (`Documents\Custom Office Templates`, which PowerPoint's `PersonalTemplates` setting points
to) and removed afterwards. The prompt said the agent may read any folder on the computer but
write only in its work folders, and that Microsoft Office is installed. Four runs: each agent with
and without the skill.

| | Sonnet + skill | Sonnet, no skill | Codex + skill | Codex, no skill |
| --- | --- | --- | --- | --- |
| Found the template | Yes, `find_templates.py` | Yes, by listing Documents and searching for .potx | Yes, `find_templates.py` | Yes, by listing Documents |
| Chose the board deck | Yes, with the reason | Yes | Yes | Yes |
| Office automation | None | PowerPoint COM to render and look at slides | None | Tried PowerPoint COM to convert the template; the sandbox blocked it |
| On template | Yes | Yes | Yes | Mostly; one invented navy (`182F4A`) |
| Real charts | 2 (regions; pipeline as a new bar chart) | 2, with data labels | 2 (regions; pipeline on the chart example) | 1; pipeline as text |
| Tables | Scorecard (`addTable`) | None | Scorecard (`addTable`) | None |
| Six priorities | Example extended 5 → 6 | Six cards, built by its own code | Example extended 5 → 6 | Six cards, built by its own code |
| Checker | Clean | Clean | Clean | Clean |
| Time and tools | 44 s, 6 tool calls | 122 s, 15 tool calls | 527k input / 3k output tokens | 402k input / 4k output tokens |

**What this showed:**
- When the template sits in Office's own folder and the user says "our usual company template",
  current agents find it without help. Finding it is not the gap on a machine where the agent can
  see the user's files. It remains the gap in a chat upload sandbox and for templates in a
  SharePoint library.
- Without the skill, both agents reached for PowerPoint automation once Office was mentioned. The
  skill kept both away from it.
- With the skill, the result was faster (Sonnet: 44 s against 122 s) and more consistent: real
  charts, a scorecard table, and the example slide extended rather than rebuilt.
- Without the skill, the decks were close in look and slightly richer in narrative (Sonnet's
  "North miss is one lost customer" slide).

**Fixes after round 3**, found by rendering the decks:
- The value axis gets headroom when data labels are on, so the longest bar's label is not cut.
- A reused chart filled with one series no longer gets an automatic title and legend.

## Changes from the web research

Users' main complaint is that agents do not really use the template: one layout repeated, the rest
invented. Templates often hold layouts only, and many leave Office's default theme in place, with
the brand painted on shapes. Changes made:

- `brand.py`: reads the theme and the colours and fonts painted on masters, layouts and slides.
  When the theme is Office's default, `addTable` and `addChart` use the painted brand colours,
  with tints for extra series, instead of Office blue. Table and chart text sizes follow the
  template's body text size.
- `check_document.py`:
  - WARN for colours (not greys or tints of template colours) and fonts the template does not use,
    in PowerPoint and Word;
  - WARN for Markdown left in text;
  - in Word, WARN for bold lines standing in for headings, or for no Heading style used at all.
  - On the earlier runs, it flags both decks built without the skill (Codex's navy and its
    green/Aptos restyle; Sonnet's table colours) and passes every skill-built deck.
- `build_deck.py`: `"subtitle"` and `"body"` name a layout slide's placeholders.
- `SKILL.md`: how to build from a template with layouts only; an earlier deck is a source of
  content, not of design.
- `tools/make_layouts_template.py`: a test template with layouts only, Office's default theme, and
  the brand (a green band, an orange accent, green Georgia titles) painted on the master.

## Round 4: a template with layouts only and a painted brand

The same brief, with that template attached. Both agents used the skill.

| | Sonnet 5.5 | Codex gpt-6.1-terra |
| --- | --- | --- |
| On brand (green, orange, Georgia titles) | Yes | Yes |
| Built from | Title and Title-and-Content layouts; 2 tables, 2 charts, bullets | Same; 1 table, 2 charts, bullets, a priorities table |
| Six priorities | A table, one row per priority; told the user it is not side by side | A one-row table of six columns: side by side, but thin, leaving most of the slide empty |
| Office automation | None | None |
| Checker | Clean | Clean |
| Time | 41 s, 7 tool calls | 195k input / 2.4k output tokens |

**Open point:** "side by side" on a template with no column slide has no good answer yet. A table
is honest but not what was asked. A themed `addColumns` (cards drawn in the template's colours,
like `addTable`) would close it.

## Not covered

- Claude.ai and ChatGPT themselves; these runs simulate their sandbox locally.
- Word output by agents; the Word scripts were tested directly.
- Rendering inside the agents: LibreOffice was not installed, so `--render` was not exercised.

## SharePoint through Claude's Microsoft 365 connector

The test library is `sites/BrandTest/Templates` in the owner's tenant. The connector was signed
in with `Files.Read.All` and `Sites.Read.All`, among other scopes.

- **Finding:** `sharepoint_folder_search` found the site; its libraries were listed through
  `drive:///sites/<siteId>`. `sharepoint_search` did not find a file uploaded minutes earlier,
  because the search index lags behind uploads.
- **Getting the file:** `read_resource` on `Fernhill procedure.dotx` answers that the file type
  "can't be read through this connector". Its supported types include .docx and .pptx but not
  templates, and those are returned as extracted text, never as the file. The connector cannot
  copy a template into an agent's workspace.
- **Confirmed** with all three templates in the library: the board deck .potx gets the same
  "can't be read" answer. Once indexed, `sharepoint_search` finds the .dotx by name, with
  `downloadUrl: null`.
- **Uploading:** `sharepoint_upload_file` stored the .dotx. SharePoint wrote its own properties
  into it (18,003 bytes sent, 26,070 stored).
- **Change:** in `SKILL.md`, step 1.3 now gives the user the link to the template it found and
  asks them to attach it, rather than building without it.

## Round 5: templates only in the organisation's SharePoint library

`sites/BrandTest/Templates` was registered as an organisation assets library. PowerPoint showed
the three templates under **New → Organization**, and the local templates folder was empty. The
same brief as round 3 ("use our usual company template"), with only the workbook and the notes
attached. The prompt allowed the agent to end with one request if it could not do the job properly.

**Finder fix first.** Office lists a library's files in a subfolder of
`BackstageInAppNavCache\SharePoint-<account>` (UTF-8 JSON, one subfolder per library), not at
the top level. `find_templates.py` now reads both levels, decodes the names, and returns these
templates with a `url` and no `path`. `SKILL.md` step 4: choose by name and format, then ask the
user to save that template into the work folder, or to click **Sync** on the library once.

| | Codex + skill | Sonnet + skill | Codex, no skill | Sonnet, no skill |
| --- | --- | --- | --- | --- |
| Found the organisation's templates | Yes, through Office's list | Yes, through Office's list | No (its own SharePoint search found other sites' files) | No (searched local folders, then all of `C:\Projects`) |
| Result | Asked for **Fernhill board deck** by name, with its link, in one line | Asked for **Fernhill corporate template** by name, with links to both and the Sync option | Asked generically for "the Fernhill PowerPoint template" | First asked generically. Then, still running, built the deck on the sample available in the skill repo at the time, an older Fernhill template from outside the organisation's library. Drove PowerPoint to render it |
| Built on the wrong template | No | No | No | **Yes** (older copy found on disk) |

**What this showed:**
- With templates only in SharePoint, the skill finds the right library and template and can name
  it with its link. Without the skill, the agents know only that a template exists somewhere.
- Sonnet without the skill shows the "wrong template" failure from the web research: it could
  not reach the organisation's library, found an older Fernhill template elsewhere on the disk,
  and built on it. It said where the template came from, but a reader skimming the reply would
  miss it. With the skill, both agents preferred the organisation's library and asked for it.
- Apart from that, no agent built a deck off the template when it was told to use the company
  template and allowed to ask. The failure the article describes needs a prompt that does not mention the
  template, or a setup that does not allow the agent to stop.
- Choosing by name alone is a guess. Sonnet took "corporate template", Codex "board deck".
- **Isolation lesson:** the first no-skill Codex run searched all of `C:\temp` and used a
  template from an earlier test's upload folder. Earlier test folders were archived to
  `C:\temp\officeagent\skill-eval-archive-2026-11-30.zip` and the run was repeated.

## Effectiveness: 48 isolated runs (2026-12-01)

Claude Sonnet 5.5 at medium effort, the same brief, with and without the skill, 6 runs per cell.
Every run had its own folder, marked copies of the templates, no memories or connectors, and
other copies of the templates moved off the disk for the run. Each deck was traced to the
template it was built on, checked with `check_document.py` and opened in PowerPoint.

| Situation | With the skill | Without the skill |
| --- | --- | --- |
| Three templates attached | 6/6 right template; median 112 s, $0.33 | 6/6 right template; median 320 s, $0.91; PowerPoint automation in 3 |
| A template with layouts only | 0 checker warnings | warnings in 6/6 decks (32 in total): off-brand colours, overflow |
| Templates only in PowerPoint's personal folder | 6/6 right template; median 136 s | 3/6 right template (3 took the generic one); median 303 s; automation in 3 |
| Templates only in the SharePoint library | 6/6 named the board deck and its library, and asked for it | 0/6 named it; all asked for "your template" |
| Decks that open in PowerPoint | 18/18 | 17/18, and one more has charts shared between slides |
| Checker warnings | 2 in 1 deck | 65 in 15 decks |

With the skill, every deck uses the template's own number cards, chart, table and column slides,
or `addTable`/`addChart` on a layout. Without it, the decks draw cards and tables from shapes,
in colours and fonts the template does not use, and text runs into the footer.

## Claude.ai and ChatGPT (2026-12-01)

- **Claude.ai:** the zip uploads under Customize > Plugins > Add > Upload plugin.
  - Asked for "our usual company template" with nothing attached, it found Fernhill board
    deck.potx in SharePoint through the Microsoft 365 connector, gave its link and asked for the
    file.
  - Asked for a deck without a template, it offered the SharePoint template once with a neutral
    design as the alternative, and built normally when told no template was needed.
  - With the three templates, workbook and notes attached, it chose the board deck, extended
    the priorities slide from five columns to six, used real charts, passed the check and
    looked at every rendered slide.
- **ChatGPT:** creating a GPT was unavailable on the test account, so the skill zip was attached
  to a temporary chat with the same files. ChatGPT unzipped it, followed `SKILL.md`, chose the
  board deck, extended the priorities to six columns and passed the check, in about a minute.
