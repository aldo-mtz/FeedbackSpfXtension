# StickyNote UAT

![StickyNote UAT with Copilot integration](assets/Screenshot%202026-03-16%20173757.png)

Developed by **Sovereign SP**.
Company website: https://sovereignsp.com

A SharePoint Framework (SPFx) Application Customizer that adds a floating, AI-powered feedback panel to every SharePoint page. Authorized users can submit text feedback and paste screenshots directly from the browser, which are saved as list items (with image attachments) in a SharePoint list. Users with a Microsoft 365 Copilot license can also get an on-demand AI summary of open feedback items with prioritization insights.

---

## Features

- **Floating feedback button** — a fixed circular button appears in the bottom-right corner of every page for authorized users.
- **Feedback panel** — clicking the button opens a Fluent UI panel where users can:
  - Enter free-text feedback.
  - Optionally choose a category (configured from a SharePoint list).
  - Assign feedback to a person via a people picker (backed by SharePoint site users).
  - Paste screenshots/images directly from the clipboard.
  - Submit the feedback, which creates an item in the `UATFeedback` list with any pasted images attached.
- **Access control** — the button and panel are only shown to users listed in the `UATUsers` list with `FeedbackEnabled` set to `1`.
- **Copilot AI summary** — users with `CopilotSummaryEnabled` set to `Yes` see a collapsible section that queries Microsoft 365 Copilot (via Graph beta) for a prioritized summary of open feedback items. The query runs on-demand (click to expand), not on page load.
- **Copilot error handling** — if the user lacks a Copilot license or permissions are missing, the error is displayed inline with a pink background instead of failing silently.
- **Session persistence** — the last "Assigned To" selection is remembered for the browser session.

---

## Screenshots

### Floating feedback button on a SharePoint page

The extension adds a circular logo button fixed to the bottom-right corner of every page. It is only visible to users who have been granted access via the `UATUsers` list.

![Feedback button on a SharePoint page](assets/image1.png)

### Feedback panel

Clicking the button opens a panel where the user can assign the feedback to a colleague, type a description, and paste any screenshots from the clipboard before submitting.

The **Category** field is displayed as a row of color swatches — one per category defined in the `UATFeedbackCategories` list. Clicking a swatch selects that category and highlights it with a border; the selected category name is shown immediately to the right of the swatches. Clicking the same swatch again does not deselect it; use **Clear** to reset the form. The panel background color updates to a softened tint of the selected category color.

![Feedback submission panel](assets/image2.png)
<img width="581" height="795" alt="image" src="https://github.com/user-attachments/assets/156c81cb-5223-46e0-bc13-122b8ddc053c" />

### Copilot AI summary (on-demand)

When `CopilotSummaryEnabled` is set to `Yes` for a user in the `UATUsers` list, a collapsible "Copilot — Open Items" section appears at the top of the panel. Clicking it triggers a Microsoft 365 Copilot query that summarizes all open feedback items with prioritization insights. If the user lacks a Copilot license, a clear error message is shown instead.

![Copilot summary panel](assets/Screenshot%202026-03-16%20173757.png)

---

## SharePoint Resources Required

The following SharePoint resources must exist in the target site before deploying the extension.


### Lists

#### `UATFeedback`
Stores submitted feedback items.

| Column        | Type            | Notes                                      |
|---------------|-----------------|--------------------------------------------|
| `Title`       | Single line text | The feedback text (or `"Screenshot Feedback"` if empty). |
| `PageURL`     | Single line text | URL of the page the feedback was submitted from. |
| `PageTitle`   | Single line text | Browser page title at time of submission.  |
| `Category`    | Single line text | Optional category selected in the panel.    |
| `AssignedToId`| Person or Group | ID of the assigned user (optional).       |

> Attachments must be enabled on this list (they are enabled by default).

#### `UATUsers`
Controls which users can see the feedback button.

| Column            | Type            | Notes                                        |
|-------------------|-----------------|----------------------------------------------|
| `UserId`          | Person or Group | The SharePoint user to grant access to.      |
| `FeedbackEnabled` | Yes/No (Boolean)| Set to `Yes`/`1` to show the feedback panel. |
| `CopilotSummaryEnabled` | Yes/No (Boolean) | Set to `Yes` to show the Copilot AI summary section in the panel. |

#### `UATFeedbackCategories`
Defines category names and sticky-note colors used in the panel dropdown.

| Column          | Type            | Notes                                               |
|-----------------|-----------------|-----------------------------------------------------|
| `Title`         | Single line text | Category label shown to users.                      |
| `CategoryColor` | Single line text | Hex color in format `#RRGGBB` (example: `#FFF59D`). |
| `SortOrder`     | Number          | Controls the left-to-right order of category swatches in the panel. |

Notes:
- The panel loads up to 5 categories ordered by `SortOrder` and renders them as color swatches.
- Clicking a swatch selects the category and displays its name to the right of the swatches.
- If no category list is found, the extension uses a built-in fallback palette.
- The selected category color is softened automatically so text remains readable over the panel background.

---

## Microsoft Graph Permissions (Required for Copilot)

This solution calls the Microsoft Graph Copilot Conversations beta endpoints. The SPFx package requests the following delegated Graph scopes:

- `Sites.Read.All`
- `Mail.Read`
- `People.Read.All`
- `OnlineMeetingTranscript.Read.All`
- `Chat.Read`
- `ChannelMessage.Read.All`
- `ExternalItem.Read.All`

After uploading the `.sppkg`, a SharePoint admin must approve these permissions in **SharePoint Admin Center -> Advanced -> API access**.

If permissions are not approved, calls to `/beta/copilot/conversations` can fail with:

- `code: unauthorized`
- `Required scopes = [...]`

---

## Build & Deploy

### Prerequisites

- Node.js `>=16.13.0 <17.0.0` or `>=18.17.1 <19.0.0`
- A SharePoint Online tenant with an App Catalog

### Install dependencies

```powershell
npm install
```

### Build for development

```powershell
gulp bundle
```

### Build for production

```powershell
gulp bundle --ship
gulp package-solution --ship
```

The packaged solution file will be output to:

```
sharepoint/solution/sovereignsp-stickynote-uat.sppkg
```

### Deploy

1. Upload `sovereignsp-stickynote-uat.sppkg` to your tenant or site-collection App Catalog.
2. Deploy and enable the app on the target site.
3. Because `skipFeatureDeployment` is `true` in `package-solution.json`, the extension is automatically registered tenant-wide. To scope it to a specific site, disable that setting and activate the feature manually.

---

## Local Development

```powershell
gulp serve
```

This starts a local dev server and launches the SharePoint Workbench for testing.

---

## Solution Details

| Property               | Value                                    |
|------------------------|------------------------------------------|
| Solution name          | `SovereignSp-StickyNote-UAT`             |
| Package name           | `sovereignsp-stickynote-uat.sppkg`       |
| Author                 | `Sovereign SP`                           |
| Company URL            | `https://sovereignsp.com`                |
| Github URL             | `https://github.com/aldo-mtz/SovereignSP-UAT-StickyNotes` |
| Component ID           | `5a1fcffd-dfeb-4844-b478-1feb4325a5a7`   |
| SPFx version           | `1.20.0`                                 |
| Solution version       | `1.6.2.0`                                |
| Tenant-wide deployment | Yes (`skipFeatureDeployment: true`)      |
