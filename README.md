# OfficeAgent skills

Agent skills from the [OfficeAgent.NET](https://github.com/ilia-sokolov/OfficeAgent.NET) project.
They work on their own in Claude and ChatGPT, and do more with OfficeAgent.NET.

## Start from your company template

When you need a deck or a document, you start from your company template. AI agents start from a
blank file, so the result comes back in their own colours, fonts and layouts, and someone has to
move it into the template by hand.

**`start-from-company-template`** makes the agent work like you do:

1. **Find the template.** The template you attach. With Microsoft 365 connected, it searches your
   organisation's template library and tells you which template fits and where it is, so you can
   attach it (the connector cannot hand over the file itself). A coding agent on your computer
   also finds the templates Office shows under File > New. You configure nothing. If you have no
   template and did not ask for one, it steps aside.
2. **Copy it.** A .potx becomes a new .pptx, a .dotx a new .docx. The template stays as it is.
3. **Pick the right slides.** The template's example slides for each point (big numbers, chart,
   table, diagram), not a design of its own.
4. **Fill them and check.** It replaces the examples, deletes the ones it did not use, and checks
   for text running off a slide before it hands the file over.

### Use it in Claude

1. Download [`start-from-company-template.zip`](https://github.com/ilia-sokolov/officeagent-skills/releases/latest/download/start-from-company-template.zip).
2. In Claude, open **Customize > Plugins**, choose **Add > Upload plugin** and upload the zip.
   **Code execution and file creation** must be on (Settings > Capabilities).
3. In a chat, attach your template and your material and ask: *"Make the Q3 review deck."*
   If you forget the template and Claude is connected to Microsoft 365, it finds your
   organisation's template and asks you to attach that one.

### Use it in ChatGPT

Attach `start-from-company-template.zip` with your template and material, and start your message
with:

> start-from-company-template.zip (attached) is a skill. In Code Interpreter, unzip it into
> /mnt/data/skill, read /mnt/data/skill/start-from-company-template/SKILL.md and follow it
> exactly. You are not on my computer, so skip step 1.4. Give me the finished file as a download.

To set it up once as a custom GPT instead, see [`chatgpt/`](chatgpt/).

### Microsoft 365 Copilot

Copilot has its own way: a Brand Kit for Copilot in PowerPoint. See [`copilot/`](copilot/).

### Use it with a coding agent

Copy the `start-from-company-template` folder into your agent's skills folder (for example
`~/.claude/skills/` for Claude Code). On your own computer it finds Office's personal and
workgroup template folders by itself.

### Limits

- It creates new documents. To edit an existing one with tracked changes, use
  `revise-existing-document`.
- In Claude and ChatGPT your template is uploaded to that service. Check your company's policy.
- The check catches charts that would break the file, example text left in, text or tables
  likely to run off a slide, colours and fonts that are not the template's, and leftover Markdown. It cannot see the page like a person, so open the file once before
  you send it.

## Revise an existing document

You give an agent a contract to redline, a deck to update or a workbook to adjust. It extracts the
text, rewrites it and hands back a new file: your styles, numbering, comments and other people's
tracked changes are gone.

**`revise-existing-document`** gives you the same file back with only the changes you asked for:

- **Word:** edits as tracked changes under your name, comments, filled fields and tables, so
  reviewers accept or reject each change in Word.
- **PowerPoint:** text, fields, tables and the data of native charts, which keep their look.
- **Excel:** cells and formulas, with the cell styles kept.

It checks every change before saving, and lists them when it hands the file back. It uses the
open-source [`officeagent`](https://github.com/ilia-sokolov/officeagent-python) Python library,
which it installs with `pip install officeagent`, so it needs an environment that can install
packages from PyPI. Where it cannot, it says so instead of editing the file another way.

Install it like the template skill: download
[`revise-existing-document.zip`](https://github.com/ilia-sokolov/officeagent-skills/releases/latest/download/revise-existing-document.zip)
and upload it to Claude, attach it in ChatGPT with the same instruction (using
`revise-existing-document/SKILL.md`), or copy the folder into your coding agent's skills folder.

## Want it on your own files?

[OfficeAgent.NET](https://github.com/ilia-sokolov/OfficeAgent.NET) is an open-source MCP server
that edits your Word, PowerPoint and Excel files where they are. It finds company templates in
read-only folders or SharePoint, previews every change, and keeps tracked changes. It runs in
Claude Desktop (one-click bundle), Claude Code, Codex, and Copilot Studio. When its tools are
available, this skill uses them.

## Make your template agent-friendly

Whoever owns the template can make agents (and people) use it better:

- One example slide per common need: title, big numbers, chart, table, two columns, divider, close.
- Real charts, not charts drawn with shapes, so the data can be replaced.
- Named layouts ("Title and Content", "Big numbers") and placeholders rather than loose text boxes.
- Short example text that says what goes there ("Say what the chart shows in the title").
- Store it where Office shows it: the organisation assets library, or a synced Templates folder.

## License

MIT.
