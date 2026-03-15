# Feedback Extension

A SharePoint Framework (SPFx) Application Customizer that adds a floating feedback panel to every SharePoint page. Authorized users can submit text feedback and paste screenshots directly from the browser, which are saved as list items (with image attachments) in a SharePoint list.

---

## Features

- **Floating feedback button** — a fixed circular button appears in the bottom-right corner of every page for authorized users.
- **Feedback panel** — clicking the button opens a Fluent UI panel where users can:
  - Enter free-text feedback.
  - Assign feedback to a person via a people picker (backed by SharePoint site users).
  - Paste screenshots/images directly from the clipboard.
  - Submit the feedback, which creates an item in the `UATFeedback` list with any pasted images attached.
- **Access control** — the button and panel are only shown to users listed in the `UATUsers` list with `FeedbackEnabled` set to `1`.
- **Session persistence** — the last "Assigned To" selection is remembered for the browser session.

---

## Screenshots

### Floating feedback button on a SharePoint page

The extension adds a circular logo button fixed to the bottom-right corner of every page. It is only visible to users who have been granted access via the `UATUsers` list.

![Feedback button on a SharePoint page](assets/image1.png)

### Feedback panel

Clicking the button opens a panel where the user can assign the feedback to a colleague, type a description, and paste any screenshots from the clipboard before submitting.

![Feedback submission panel](assets/image2.png)

---

## SharePoint Resources Required

The following SharePoint resources must exist in the target site before deploying the extension.

### Launcher Logo Image

The feedback button displays a logo image uploaded to the site's **SiteAssets** library.

| Property  | Value                    |
|-----------|--------------------------|
| Library   | `SiteAssets`             |
| File name | `sovereignlogo_s.png`    |
| Dimensions | 42 × 42 px (recommended) |

To use your own image, upload it to `SiteAssets` and update the `launcherLogoUrl` constant in [src/extensions/injectCss/components/FeedbackPanel.tsx](src/extensions/injectCss/components/FeedbackPanel.tsx):

```ts
const launcherLogoUrl: string = 'https://<tenant>.sharepoint.com/sites/<site>/SiteAssets/<your-image>.png';
```

---

### Lists

#### `UATFeedback`
Stores submitted feedback items.

| Column        | Type            | Notes                                      |
|---------------|-----------------|--------------------------------------------|
| `Title`       | Single line text | The feedback text (or `"Screenshot Feedback"` if empty). |
| `PageURL`     | Single line text | URL of the page the feedback was submitted from. |
| `PageTitle`   | Single line text | Browser page title at time of submission.  |
| `AssignedToId`| Person or Group | ID of the assigned user (optional).       |

> Attachments must be enabled on this list (they are enabled by default).

#### `UATUsers`
Controls which users can see the feedback button.

| Column            | Type            | Notes                                        |
|-------------------|-----------------|----------------------------------------------|
| `UserId`          | Person or Group | The SharePoint user to grant access to.      |
| `FeedbackEnabled` | Yes/No (Boolean)| Set to `Yes`/`1` to show the feedback panel. |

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
sharepoint/solution/sovereignsp-feedback-extension.sppkg
```

### Deploy

1. Upload `sovereignsp-feedback-extension.sppkg` to your tenant or site-collection App Catalog.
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
| Solution name          | `SovereignSp-Feedback-Extension`         |
| Package name           | `sovereignsp-feedback-extension.sppkg`   |
| Component ID           | `5a1fcffd-dfeb-4844-b478-1feb4325a5a7`  |
| SPFx version           | `1.20.0`                                 |
| Tenant-wide deployment | Yes (`skipFeatureDeployment: true`)      |
