# EasyLife 365 OneNote Template Function

[Deutsche Anleitung](README_DE.md)

This Azure Function copies OneNote templates into the new OneNote notebook created by EasyLife 365 when provisioning a Microsoft 365 group or team.

Templates can be stored in a SharePoint site or a Microsoft 365 group. The function copies one or more sections, including their pages. The target group does not need to be known in advance: EasyLife sends its ID to the webhook after provisioning.

**Authors:** Andy Bui, uniQconsulting ag

## Requirements

- Microsoft 365 tenant with an existing OneNote template
- Azure subscription
- GitHub account
- EasyLife 365 permission to create a Team & Group automation
- Azure Function App running Node.js on Flex Consumption or another supported plan
- Microsoft Entra app registration for Microsoft Graph

## Quick Start

1. Fork this repository on GitHub.
2. Add the three Azure deployment secrets under **Settings → Secrets and variables → Actions** in your fork.
3. Connect the Function App to your fork through Azure Deployment Center, or use the workflow already included in this repository.
4. Configure the Microsoft Graph app registration and Function App settings.
5. Create a Function key.
6. Create and activate an EasyLife OneNote automation step with a webhook.
7. Provision a test group and verify the new OneNote notebook.

## 1. Fork the Repository

Open this repository on GitHub and select **Fork**. Use your fork as the deployment source. The steps below apply to your fork, not the upstream repository.

Cloning locally is optional. If you want to develop locally:

```powershell
git clone https://github.com/<organisation-or-user>/<your-fork>.git
cd easylife-onenote-extension
npm install
npm run build
```

## 2. Create the Azure Function App

Create a Function App in the Azure portal with these settings:

- Runtime stack: **Node.js**
- Node version: **22 LTS** or another LTS version supported by the repository
- Region: choose the region required by your organisation
- Hosting: **Flex Consumption** is supported and requires OIDC deployment
- Operating system: Linux

Open **Deployment Center** and connect the Function App to your GitHub fork:

1. Source: **GitHub**
2. Select the organisation or user
3. Select the repository
4. Branch: `main`
5. Build provider: **GitHub Actions**
6. For Flex Consumption, select **User-assigned identity** or OIDC authentication

Azure normally creates a workflow under `.github/workflows/`. It must use `azure/login@v2` with OIDC and include:

```yaml
permissions:
  id-token: write
  contents: read
```

Publish Profiles are not suitable for Flex Consumption because Kudu and ZipDeploy are not available there.

### GitHub Deployment Secrets

Deployment Center can create these secrets automatically. If you configure the workflow manually, add the following secrets to your fork under **Settings → Secrets and variables → Actions**:

| Secret | Value |
|---|---|
| `AZURE_CLIENT_ID` | Client ID of the deployment identity |
| `AZURE_TENANT_ID` | Microsoft Entra tenant ID |
| `AZURE_SUBSCRIPTION_ID` | Azure subscription ID |

The workflow deploys to the Function App named in the repository variable `AZURE_FUNCTIONAPP_NAME`. Add it under **Settings → Secrets and variables → Actions → Variables** in your fork, otherwise the workflow targets the upstream Function App and the deployment fails.

| Variable | Value |
|---|---|
| `AZURE_FUNCTIONAPP_NAME` | Name of your own Function App |

If you connect your Function App through Azure Deployment Center instead, Azure commits its own workflow file with its own secret names. In that case delete or ignore the workflow included here so both do not run.

The deployment identity needs at least **Contributor** or **Website Contributor** on the Function App. A federated credential for your fork and the `main` branch is also required.

## 3. Configure Microsoft Graph

The Function App uses a separate Microsoft Entra app registration for Microsoft Graph. The existing EasyLife app registration is not required for the Function Key webhook configuration.

In **API permissions → Add a permission → Microsoft Graph → Application permissions**, add:

- `Sites.ReadWrite.All`
- `Group.Read.All`

Only required for pinning a Teams tab:

- `Channel.ReadBasic.All`
- `TeamsTab.Create`

When `removeTab` is used, or the tab name has to be corrected, `TeamsTab.Create` is not sufficient. Use instead:

- `TeamsTab.ReadWriteForTeam.All`

That single permission covers creating, reading, renaming, and removing tabs, and replaces `TeamsTab.Create`.

Optional, for attempting to preconfigure the OneNote tab:

- `Notes.Read.All`

Then select **Grant admin consent** for the tenant.

> **Why not the OneNote API?** Microsoft Graph rejects app-only tokens for the OneNote API (error `40001`, enforced since 31 March 2025). This project therefore copies OneNote sections as their underlying `.one` files through the SharePoint Drive API, which still supports app-only access. `Notes.ReadWrite.All` is not required.

Under **Certificates & secrets**, create a client secret. Copy the secret value immediately; it cannot be fully displayed again later.

## 4. Configure the Function App

In Azure, open **Function App → Settings → Environment variables** and add these Application Settings:

| Setting | Value |
|---|---|
| `GRAPH_TENANT_ID` | Microsoft 365 tenant ID |
| `GRAPH_CLIENT_ID` | Client ID of the Graph app registration |
| `GRAPH_CLIENT_SECRET` | Client secret of the Graph app registration |

### Experimental asynchronous webhook

The existing synchronous behavior remains the default. Set `ONENOTE_ASYNC_ENABLED=true` to test the queue-based mode. `AzureWebJobsStorage` must contain a Storage Account **connection string**; identity-based `AzureWebJobsStorage__...` settings are not yet supported by this prototype. The Functions host needs access to Queue Storage and Blob Storage. For local testing, Azurite can be used with `AzureWebJobsStorage=UseDevelopmentStorage=true`.

The webhook returns HTTP `202` with a `jobId` only after the job is stored in the `onenote-provisioning` queue. `202` means **accepted**, not copied successfully. Storage failures return `503` so EasyLife can retry. The background trigger copies sections; notebook cloning with `targetNotebookName` is explicitly rejected with `400` in asynchronous mode.

A blob lease prevents concurrent processing of the same group across instances. Identical completed jobs are identified by group ID, EasyLife request ID (if present), and resolved parameters; their markers are stored in the `onenote-provisioning-state` container. Changed parameters create a new job. Without a request ID, identical jobs for the same group are treated as the same job indefinitely. Do not remove markers while delayed duplicate deliveries are possible.

The Functions host retries failed messages and moves them to `onenote-provisioning-poison` after ten deliveries. The outcome is visible in Application Insights / Function logs using `jobId`; it is **not** subsequently reported to EasyLife. Monitor the poison queue and investigate failures manually. The prototype does not configure automatic alerts.

**Limitation:** The queue and the copy do not share a transaction. If the worker crashes or loses its lease after copying but before recording completion, a retry can copy again and overwrite intervening edits. Different jobs for the same group are serialized but may also overwrite the same section sequentially. Test with disposable teams and establish a safe recovery strategy before production use.

### SharePoint Site Template

For a template stored in a site such as `https://<tenant>.sharepoint.com/sites/<site>`:

| Setting | Value |
|---|---|
| `DEFAULT_TEMPLATE_SITE_URL` | Full SharePoint site URL |
| `DEFAULT_TEMPLATE_NOTEBOOK_NAME` | OneNote notebook name, for example `Template` |
| `DEFAULT_TEMPLATE_SECTION_NAMES` | Optional comma-separated section names; empty means all sections |
| `DEFAULT_TARGET_SECTION_NAMES` | Optional comma-separated target names; empty keeps the source names |

Example:

```text
DEFAULT_TEMPLATE_SITE_URL=https://contoso.sharepoint.com/sites/OneNoteTemplates
DEFAULT_TEMPLATE_NOTEBOOK_NAME=Template
DEFAULT_TEMPLATE_SECTION_NAMES=Meetings,Documentation
DEFAULT_TARGET_SECTION_NAMES=Meetings,Documentation
```

### Microsoft 365 Group Template

Alternatively, use a template group:

| Setting | Value |
|---|---|
| `DEFAULT_TEMPLATE_GROUP_ID` | Group ID of the template group |
| `DEFAULT_TEMPLATE_NOTEBOOK_NAME` | Optional template notebook name |
| `DEFAULT_TEMPLATE_SECTION_NAMES` | Optional comma-separated section names |
| `DEFAULT_TARGET_SECTION_NAMES` | Optional comma-separated target names |

Template settings can remain empty when all values are supplied in the webhook URL.

## 5. Configure the EasyLife Webhook

Open or create a **Team & Group** automation step in EasyLife 365 and select **OneNote**:

1. Enable **OneNote**.
2. Under **Sections**, define at least one section, for example `Meetings`. EasyLife creates this section in the new notebook.
3. Keep **Provision default notebook** enabled under **Naming**.
4. Enable **Notify via webhook**.
5. Select **Code authentication**.
6. Enter the Function key in **Authentication code**.
7. Select **Activate and save** to activate the automation step.

Use this as the webhook URL:

```text
https://<function-app-name>.azurewebsites.net/api/onenote-template
```

If your EasyLife version does not send the authentication code as the `x-functions-key` header, the Function also accepts a `code` query parameter. Prefer the **Authentication code** field, because keys in URLs can end up in logs and configuration views.

Find the Function key under **Function App → Functions → provisionOneNoteTemplate → Function keys**.

### Select a Template Per Automation

Query parameters override the Function App settings. For a SharePoint notebook named `Template`:

```text
https://<function-app-name>.azurewebsites.net/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FOneNoteTemplates&templateNotebookName=Template&templateSectionName=Meetings&targetSectionName=Meetings
```

To copy all sections, omit `templateSectionName`:

```text
https://<function-app-name>.azurewebsites.net/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FOneNoteTemplates&templateNotebookName=Template
```

To copy multiple sections:

```text
...&templateSectionName=Meetings,Documentation,Agenda
```

### Combine Several Templates

`templateNotebookName`, `templateSiteUrl`, and `templateGroupId` accept comma-separated lists. Several notebooks of the same site:

```text
...&templateNotebookName=Template,Status%20meeting
```

Several sites:

```text
...&templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FA,https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FB
```

Without `templateNotebookName`, every notebook of the given sites is treated as a template. Combined with `templateSectionName` this picks a section without knowing its notebook:

```text
...&templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FOneNoteTemplates&templateSectionName=Meeting%20Notes&targetSectionName=%40default
```

If a section name exists in several notebooks, the first match wins. If one site or notebook is unreachable, the remaining sources are still processed.

Every parameter accepts singular and plural spellings as well as repeated query parameters. `templateNotebook`, `templateNotebooks`, `templateNotebookName`, and `templateNotebookNames` are equivalent; the same applies to `templateSite`, `templateGroup`, `templateSection`, and `targetSection`. These variants are valid too:

```text
...&templateNotebooks=Template,Status%20meeting
...&templateNotebook=Template&templateNotebook=Status%20meeting
```

Without any parameter, every section of every template notebook found is copied 1:1 under its original name.

### Clone the Whole Notebook Instead of Copying Sections

Teams pins a channel's OneNote tab to the channel section and hides the section list. To keep the template's sections under their own names, copy the **whole notebook** into the group site and pin it as a separate tab.

Setting `targetNotebookName` switches to this mode. The notebook created by EasyLife stays untouched:

```text
...&templateNotebookName=Notes&targetNotebookName=Template
```

Add `createTeamsTab` to pin the copied notebook as a tab in the primary channel. Without this parameter **no** tab is created:

```text
...&templateNotebookName=Notes&targetNotebookName=Template&createTeamsTab=true
```

`createTeamsTab=true` reuses the name from `targetNotebookName`. A different tab name can be passed directly:

```text
...&targetNotebookName=Template&createTeamsTab=Meetings
```

`createTab`, `pinTab`, `addTab`, and `tabName` are equivalent spellings. `false`, `0`, or `no` disable pinning explicitly.

#### Choose the Tab Type

Teams only embeds tabs backed by a dedicated app. A website tab pointing at a SharePoint URL is never embedded, because SharePoint forbids rendering inside a frame. `tabType` therefore selects the app:

| `tabType` | Behaviour |
|---|---|
| `onenote` (default) | embedded OneNote tab; one user selects the notebook once through **Set up tab** |
| `library` | embedded SharePoint file view of the notebook folder |
| `website` | opens in the browser instead of embedding |

```text
...&targetNotebookName=Template&createTeamsTab=true&tabType=onenote
```

Microsoft Graph does not accept a configuration for OneNote tabs. The tab is therefore pinned unconfigured, and the first user picks the cloned notebook once. After that the view is fully embedded, including the section list.

Before that, the function tries to resolve the notebook through the OneNote API. With an app-only token that API has answered with `40001` since 31 March 2025; the error then appears in the response under `oneNoteApiError`.

With `tabNotebookId=auto` the notebook id is derived from the SharePoint sourcedoc id instead, which configures the tab directly and removes the manual selection:

```text
...&createTeamsTab=true&tabType=onenote&tabNotebookId=auto
```

This format is undocumented. If the tab renders incorrectly, simply drop the parameter again.

#### Make Names Unique

OneNote numbers notebooks that share a display name for the same user. Anyone who is a member of several teams therefore sees the tab as `Template (1)` once they open it. A unique notebook name fixes this, using the `{group}` placeholder that is replaced by the team name:

```text
...&targetNotebookName=Template%20%7Bgroup%7D&createTeamsTab=Template
```

`Template {group}` then becomes `Template Contoso Project`, for example. The tab itself can keep the short name `Template`. Teams names its own notebook `<Team> Notebook` for exactly the same reason.

`{groupName}` is an equivalent spelling.

#### Remove Tabs

`removeTab` unpins tabs of the primary channel by display name, for example the empty EasyLife notebook:

```text
...&createTeamsTab=true&removeTab=Notes
```

Several names can be passed comma-separated. Only the tab is removed; the notebook itself stays in SharePoint. This requires the `TeamsTab.ReadWriteForTeam.All` permission.

#### Choose the Target Library

By default the cloned notebook goes into the same library as the group notebook, usually **Site Assets**. `targetLibrary` selects a different library of the team site:

```text
...&targetNotebookName=Template&targetLibrary=Documents
```

`Documents` is the library shown under **Files** in Teams, which can be easier to find for backup tools and for users.

However, the Teams **Files** tab does not show the root of the library but the channel folder, which is `General` for the default channel regardless of display language. `targetFolder` places the notebook exactly there:

```text
...&targetNotebookName=Template&targetLibrary=Documents&targetFolder=General
```

Without `targetFolder` the notebook sits in the library root and is not visible under **Files** in Teams.

If pinning fails, for example because the permission is missing, the copied notebook still remains and the response contains `tabError`.

In this mode `templateSectionName` and `targetSectionName` are ignored, because the notebook is copied with all of its sections.

### Control the Target Section

By default the template's own section is preserved: a separate section with the same name is created in the target notebook. Simply omit `targetSectionName`.

`targetSectionName` controls where the section is copied to:

| Value | Result |
|---|---|
| omitted or `@source` | separate section using the template's name |
| `@default` | overwrites the default section (`General`, `Allgemein`, ...) |
| any name | separate section with exactly that name |

Keep the template's section:

```text
...&templateSectionName=Status%20meeting
```

The same, stated explicitly:

```text
...&templateSectionName=Status%20meeting&targetSectionName=%40source
```

A custom target name:

```text
...&templateSectionName=Status%20meeting&targetSectionName=Meetings
```

Both can be mixed per section:

```text
...&templateSectionName=Status%20meeting,Documentation&targetSectionName=%40source,%40default
```

The Teams channel tab is pinned to the notebook's default section, which is named differently per tenant language (`General`, `Allgemein`, ...). Use `@default` to overwrite exactly that section, so the template appears where users look first. No separate section is created in that case:

```text
...&templateSectionName=Status%20meeting&targetSectionName=%40default
```

The function looks specifically for a known default section (`General`, `Allgemein`, `Meeting Notes`, etc.). If several are present, it uses the first one found; this does not guarantee selection of the section linked to the Teams tab. If no recognized name is present, the function returns an error instead of overwriting an arbitrary section. With `@default`, the template is first copied and verified under its own file name. The empty EasyLife default section is then removed unless it is also an intentional target. This leaves exactly one populated section for a single-section template.

An empty section generated by EasyLife can be removed after copying:

```text
...&removeTargetSection=General
```

Multiple sections can be removed with a comma-separated list. `removeTargetSection` refers to the file name in the target notebook and runs only after all template sections have been copied.

> **Display name versus file name:** The function works on the `.one` files, but the section name shown in OneNote is stored **inside** the file. If a section was renamed in OneNote, the two can differ: the file may be called `Status meeting.one` while OneNote displays `Meeting Notes`. `templateSectionName` always refers to the **file name**, which the error message lists under `Available sections`. The name displayed in the target still comes from the file, so it stays `Meeting Notes` regardless of `targetSectionName`.

The target group is not configured in the URL. EasyLife sends the new group ID after provisioning, normally under `group.id`.

### Recipes: Building the Right URL

The examples below build on each other. Start at level 1 and add only what you actually need. Placeholders:

```text
<app>   = func-app-easylife365-onenote-extension.azurewebsites.net
<site>  = https://contoso.sharepoint.com/sites/Templates
```

In every example `<site>` is URL encoded as `https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates`. Spaces become `%20` and `@` becomes `%40`.

#### Level 1: Copy Everything From a Template

The shortest possible call. Every section of every notebook in the site is copied into the EasyLife notebook under its original name.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates
```

#### Level 2: Pick One Template Notebook

Useful as soon as the site holds several notebooks.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates&templateNotebookName=Template
```

#### Level 3: Copy a Single Section

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates&templateNotebookName=Template&templateSectionName=Meetings
```

Several sections comma-separated: `&templateSectionName=Meetings,Documentation`

#### Level 4: Show the Content Directly in the Teams Tab

The channel tab **Notes** is pinned to the default section. `@default` overwrites exactly that section, so users see the content without a click. No separate section is created.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates&templateNotebookName=Template&templateSectionName=Meetings&targetSectionName=%40default
```

#### Level 5: Own Notebook With Its Own Tab

Recommended when the template's section structure should stay visible. The whole notebook is cloned and pinned as an embedded OneNote tab. `tabNotebookId=auto` removes the one-time selection dialog.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates&templateNotebookName=Template&targetNotebookName=Project&createTeamsTab=true&tabType=onenote&tabNotebookId=auto
```

#### Level 6: Hide the Empty EasyLife Tab

Like level 5, and additionally removes the empty **Notes** tab. The notebook itself stays in SharePoint.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates&templateNotebookName=Template&targetNotebookName=Project&createTeamsTab=true&tabType=onenote&tabNotebookId=auto&removeTab=Notes
```

#### Level 7: Control Where the Notebook Is Stored

Places the cloned notebook in the **Documents** library, which is what the Teams **Files** tab points to.

```text
https://<app>/api/onenote-template?templateSiteUrl=https%3A%2F%2Fcontoso.sharepoint.com%2Fsites%2FTemplates&templateNotebookName=Template&targetNotebookName=Project&targetLibrary=Documents&createTeamsTab=true&tabType=onenote&tabNotebookId=auto&removeTab=Notes
```

### Which Variant Fits?

| Goal | Recommended level |
|---|---|
| Content visible immediately, no extra tab | Level 4 with `targetSectionName=@default` |
| Keep the template's section names | Level 5 |
| Tidy channel bar without an empty notebook | Level 6 |
| Notebook should be discoverable under **Files** | Level 7 |
| Combine several templates | Level 3 with comma-separated lists |

### Parameter Reference

| Parameter | Default | Effect |
|---|---|---|
| `templateSiteUrl` | – | Site holding the template; required unless `templateGroupId` is set |
| `templateGroupId` | – | Alternative source: a Microsoft 365 group |
| `templateNotebookName` | all notebooks | restricts to specific notebooks |
| `templateSectionName` | all sections | restricts to specific sections; expects the **file name** |
| `targetSectionName` | `@source` | `@source`, `@default`, or a custom name |
| `targetNotebookName` | – | switches to cloning the notebook |
| `targetLibrary` | library of the group notebook | target library for the clone |
| `createTeamsTab` | off | pins a tab; accepts `true` or a name |
| `tabType` | `onenote` | `onenote`, `library`, or `website` |
| `tabNotebookId` | – | `auto` configures the tab without the selection dialog |
| `removeTab` | – | removes tabs by display name |
| `removeTargetSection` | – | removes target sections by file name after copying |

Every parameter accepts singular and plural spellings as well as comma-separated lists. If a parameter is missing from the URL, the matching application setting applies.

## 6. Test the Installation

1. Verify that the template notebook exists and its sections contain at least one page.
2. Verify that the Graph app has received admin consent.
3. Verify that the Function App is deployed and its Application Settings are saved.
4. Save the EasyLife step with **Activate and save**.
5. Provision a test group.
6. In Azure, open **Function App → Functions → provisionOneNoteTemplate → Invocations**.
7. Check the HTTP result and the copied pages in the target OneNote notebook.

A successful response looks like this:

```json
{
  "status": "ok",
  "sectionsCopied": [{ "from": "meetings", "to": "general" }],
  "templateNotebooks": ["Site Assets/Template Notebook"],
  "targetNotebook": "Site Assets/Contoso Project Notebook",
  "filesInTargetNotebook": ["General.one", "Contoso Project Notebook.onetoc2"]
}
```

## Troubleshooting

| Result | Cause or solution |
|---|---|
| `401` | The Function key is missing or incorrect. Select **Code authentication** in EasyLife and use the current key. |
| `400` | The EasyLife payload has no group ID, or `templateSiteUrl` / `templateGroupId` is missing. |
| `403` | The Graph app is missing `Sites.ReadWrite.All` or admin consent. |
| `Notebook "..." not found` | Use the **notebook** name, not the section name. The error lists every library and folder that was inspected. |
| Section not found | Use the exact section name from the template notebook. If no section is specified, all sections are copied. |
| Sections do not appear in OneNote | See below. |

### Sections do not appear in OneNote

The function waits up to 150 seconds for Microsoft Graph to confirm the copy and verifies that each target `.one` file has the same size as its template file. If Graph reports a failure, the status cannot be checked, or the files do not match before the timeout, the webhook returns an error instead of reporting success. EasyLife can then show or retry the failed run.

After a confirmed copy, OneNote still needs to add section files to its table of contents (`.onetoc2`) when the notebook is opened and synchronised, so newly copied sections can take a moment to show up.

Check the invocation result first. `filesInTargetNotebook` lists what is physically present in the target folder:

```json
{ "filesInTargetNotebook": ["Open Notebook.onetoc2", "Vorlage.one"] }
```

If the `.one` files are listed, the copy worked and the issue is OneNote indexing:

1. Close the notebook in Teams and open it again.
2. Open the notebook once in the OneNote desktop app, which forces a folder rescan.
3. In SharePoint, open **Site Assets → &lt;group&gt; Notebook** to confirm the files are there.

EasyLife may retry a failed webhook several times, so repeated identical errors are expected.

## Security

- Never commit client secrets, Function keys, or GitHub secrets to Git, README files, or screenshots.
- `local.settings.json` is local only and is excluded by `.gitignore`.
- Rotate production secrets regularly, or use certificates and managed identities where appropriate.
- The Function only writes to the newly provisioned group received from EasyLife; the target group ID is not configured in advance.

## Development

```powershell
npm install
npm run build
```

For local execution with Azure Functions Core Tools:

```powershell
func start
```

The HTTP Function is defined in [src/functions/provisionOneNoteTemplate.ts](src/functions/provisionOneNoteTemplate.ts). Microsoft Graph and OneNote logic is in [src/services](src/services).

## License and Ownership

This project was created for uniQconsulting ag. Licensing and reuse should be agreed with uniQconsulting ag.
