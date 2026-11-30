# Microsoft 365 Copilot

Copilot does not load downloadable skills the way Claude does. It has its own way to start from
the company template, and an agent can be built on top of it.

## 1. Brand Kit for Copilot in PowerPoint (recommended)

Microsoft's built-in route. Someone who manages the brand sets it up once:

1. Create a Brand Kit and add the company template (made in desktop PowerPoint), logos, fonts and
   colours. A Brand Kit can link an existing organisation assets library instead of uploading the
   templates again.
2. Turn on the strict template setting if decks must use only the template's slide masters and
   layouts.
3. Publish the kit and share it with the people who make decks.

Then anyone with Copilot in PowerPoint: open the Copilot pane, choose **+ > Select brand**, pick the
company's kit, and give the brief. Copilot uses the template first and the brand rules second.

Known limits, as of November 2026: the user picks the brand kit themselves (Copilot does not pick
it from the prompt), and "Select brand" appears only once the kit is published and shared.
Microsoft's page: [Manage template settings in your Brand Kit for Copilot in PowerPoint](https://support.microsoft.com/en-us/powerpoint/copilot/manage-brand-kit-template-settings-in-powerpoint).

## 2. A "Start from my template" agent (not yet tested)

Agent Builder agents in Microsoft 365 Copilot run Python through code interpreter and can return
Word and PowerPoint files. It is not yet confirmed that an agent can open a given .pptx/.potx and
build from it, so this route is unpublished until it has been tested in a tenant.

The intended set-up: an Agent Builder agent with the instructions from
[`../chatgpt/instructions.md`](../chatgpt/instructions.md), the organisation template library as
knowledge, and the scripts attached; shared with colleagues by link.

## 3. OfficeAgent.NET through Copilot Studio (for IT)

[OfficeAgent.NET](https://github.com/ilia-sokolov/OfficeAgent.NET) runs as an MCP server that
Copilot Studio can call (Azure deployment and connector included). It finds templates in a
read-only SharePoint library, previews every change and keeps tracked changes. It needs IT to set
up.
