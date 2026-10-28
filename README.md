# Flow Chart Drafting Tool

An SPFx web part for drafting and reviewing manufacturing-process flowcharts in SharePoint.

## Prerequisites

- SharePoint Online tenant and a development site.
- Node.js 22 LTS (SPFx 1.23.2 requires Node.js `>=22.14.0 <23.0.0`).
- npm and a modern browser.
- A SharePoint document library for diagram JSON files. Enable library versioning and apply the company’s Internal Use Only controls.

## Development

```powershell
pnpm install
pnpm run build
pnpm start
```

Use the SharePoint hosted workbench at `https://<tenant>.sharepoint.com/sites/<site>/_layouts/15/workbench.aspx` to test the web part. Add the **Flow Chart Drafting Tool** web part to a page and set its library title to the document library created for diagrams.

## MVP behavior

- Diagrams are stored as JSON files in the configured library. Each branch is a separate file.
- Each explicit save appends a full revision snapshot to that branch file.
- Editing is exclusive: the editor creates a lock file in the same library. Use **Finish editing** to release it. If a browser closes unexpectedly, a site owner can remove the matching `.lock.json` file from the library after confirming the editor is no longer active.
- Restore creates a new revision when saved; it does not erase later history.
- PDF export fits the complete diagram onto an A3 landscape page.

The app does not replace manufacturing change control or provide native Visio `.vsdx` compatibility. Treat diagrams as draft material until separately reviewed and approved.

## Build package

```powershell
pnpm run package
```

Upload `sharepoint\solution\flow-chart-drafting-tool.sppkg` to the tenant app catalog through the company’s approved deployment process.
