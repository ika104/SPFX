# Deployment — Licenses and Certifications Calendar web part

SPFx web part (React, SPFx 1.21.1). Reads/writes the **Global Calendar** list
(display name "Licenses and Certifications Calendar") on
`/sites/DigitalHUBSupportSite`, with cascading Department/Section lookups from the
**CC Departments1** and **CC Sections** lists.

## Build the package

Requires Node.js v22 and the SPFx toolchain (`gulp`, `yo`, `@microsoft/generator-sharepoint@1.21.1`).

```powershell
npm install
gulp bundle --ship
gulp package-solution --ship
```

Output package:

```
sharepoint/solution/licenses-certifications-calendar.sppkg
```

Client-side assets are bundled inside the package (`includeClientSideAssets: true`),
so no external CDN is required.

## Publish to SharePoint (requires a SharePoint / Global admin)

1. Open the **SharePoint Admin Center**: `https://citycementcompany-admin.sharepoint.com`
2. **More features → Apps → Open** (this is the tenant **App Catalog**). If none exists,
   create one from that page first.
3. **Upload** `licenses-certifications-calendar.sppkg`.
4. In the deploy dialog, check **"Make this solution available to all sites in the
   organization"**, then **Deploy**.

No API-permission approvals are needed — the web part runs under each signed-in user's
own permissions (via PnPjs `SPFx` context).

## Add the web part to a page (no admin needed)

On `/sites/DigitalHUBSupportSite`:

1. **Site contents → New → App →** add **"Licenses and Certifications Calendar"**.
2. Edit (or create) a page → **+** → search **"Licenses and Certifications Calendar"** →
   add it → **Publish** the page.

## Permissions the end users need

- **Contribute** on the *Global Calendar* list (to add/edit/delete; edit & delete are
  further restricted in-app to each item's Owner or creator).
- **Read** on *CC Departments1* and *CC Sections* (source of the cascading dropdowns).

## Prerequisites / gotchas on the list

- The web part references the list by its **server-relative URL** `Lists/Global Calendar`
  (hard-coded), so it must be added on `/sites/DigitalHUBSupportSite`. To reuse it on
  another site/list, the list references in `src/webparts/certificatesCalendar/models/fields.ts`
  would need to change (or be made property-pane configurable).
- The legacy combined **"Department - Section"** lookup column must **not** be *Required*
  on the list — the form does not write to it, so a Required setting would block saves.
- Verified internal field names are documented in
  [`docs/superpowers/notes/field-names.md`](superpowers/notes/field-names.md).

## Local development / testing

```powershell
gulp trust-dev-cert   # one-time, approve the Windows prompt
gulp serve --nobrowser
```

Then open the hosted workbench and add the web part:
`https://citycementcompany.sharepoint.com/sites/DigitalHUBSupportSite/_layouts/15/workbench.aspx`

Unit tests:

```powershell
npm test
```
