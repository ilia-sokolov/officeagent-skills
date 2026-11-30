# Where company templates live

Office shows three kinds of template when you start a new document, and `find_templates.py`
looks in the same places.

| Kind | Where it is | How it is found without asking |
| --- | --- | --- |
| Organisation | A SharePoint library an admin registers as the organisation assets library (`Add-SPOOrgAssetsLibrary -OrgAssetType OfficeTemplateLibrary`). It fills the organisation's tab under File > New in the desktop apps. | Through Microsoft 365, SharePoint or OneDrive tools: search for .potx/.dotx. On the user's computer: a OneDrive-synced copy of the library, or Office's cache of SharePoint listings (`%LOCALAPPDATA%\Microsoft\Office\16.0\BackstageInAppNavCache\SharePoint-<account>`), which holds the library once Office has shown it. The cache is undocumented: treat it as a hint. |
| Workgroup | A shared folder IT sets with the "Workgroup templates path" policy. Shown on the Shared tab. | The `SharedTemplates` value under `HKCU\Software\Policies\Microsoft\Office\16.0\Common\General` (or the same path without `Policies`). |
| Personal | Where "Save as template" puts a template, by default `Documents\Custom Office Templates`. Shown on the Personal tab. | The `PersonalTemplates` value under `HKCU\Software\Microsoft\Office\16.0\<App>\Options`. On a Mac: `~/Library/Group Containers/UBF8T346G9.Office/User Content/Templates`. |

Order of preference: organisation, workgroup, personal. A template the user attaches counts as
their choice and comes before the personal folder.

What is not a company template: Word's `Normal.dotm`, Office's downloaded LiveContent, and the
online templates Microsoft shows on the start page (cached under `DocumentTemplateCache` in the
registry). `find_templates.py` skips them.

In a cloud chat (Claude, ChatGPT) the agent cannot see the user's computer. There the template
comes from an attachment or from a SharePoint/OneDrive connector.
