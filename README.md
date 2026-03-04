# SPFx File Drag Bridge

A **SharePoint Framework (SPFx) List View Command Set** extension that lets users prepare document library files for **native drag-and-drop** into Outlook, Microsoft Teams, desktop, or any app that accepts file drops. It fixes the limitation where SharePoint list items cannot be dragged directly as files in modern browsers.

[![SPFx](https://img.shields.io/badge/SPFx-1.21.1-green.svg)](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/sharepoint-framework-overview)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

---

## Features

- **Prepare for Drag & Drop** command on document libraries and lists (when one or more items are selected).
- Opens a dialog listing the selected files; each file is **downloaded in the background** and cached.
- **Drag one or multiple files** from the dialog into Outlook, Teams, Explorer, or other targets—they are real `File` objects.
- **File cache**: Reopening the dialog reuses already-downloaded files (no re-fetch).
- **Selection**: All items selected by default; selection is preserved when files finish loading.
- **Localization**: English (en-us) and French (fr-fr) via SPFx loc; command title and all dialog strings are localized.
- **File type icons**: Uses [@fluentui/react-file-type-icons](https://www.npmjs.com/package/@fluentui/react-file-type-icons) for consistent Office-style icons.
- **Browser note**: Drag-and-drop of multiple `File` objects works best in **Edge or Chrome**; Firefox has limitations (a warning is shown in the dialog).

---

## Prerequisites

- **Node.js**: LTS version supported by SPFx 1.21 (see [package.json](package.json) `engines`; typically Node 18.x or 22.x).
- **SharePoint**: A modern SharePoint Online site (or compatible) with a document library or list.
- **SPFx toolchain**: Familiarity with `gulp bundle`, `gulp package-solution`, and deploying `.sppkg` to the app catalog.

---

## Installation & Build

```bash
# Clone the repository
git clone https://github.com/Youssef-El-Garmit/SPFx.FileDragBridge.git
cd SPFx.FileDragBridge

# Install dependencies
npm install

# Build (production bundle)
gulp bundle --ship

# Create the SharePoint package
gulp package-solution --ship
```

The package is generated at `sharepoint/solution/spfx-file-drag-bridge.sppkg`.

---

## Deployment

1. **Upload the package** to your SharePoint App Catalog (Tenant or Site Collection).
2. **Deploy the solution**: In the App Catalog, select the package and click **Deploy**.
3. **Add the app to a site**: From the target site, go to **Site contents** → **New** → **App** → **From your organization**, then add **File Drag and Drop Bridge By Nemoura** (or the name defined in [config/package-solution.json](config/package-solution.json)).
4. The command **Prepare for Drag & Drop** appears in the document library (or list) toolbar when you select one or more files.

---

## Usage

1. In a document library (or list where the extension is registered), select one or more files.
2. Click **Prepare for Drag & Drop** in the toolbar.
3. In the dialog, wait for files to finish loading (or use cached ones). You can change selection; drag is disabled while any selected item is still loading.
4. Drag the row(s) or use the selection to drag multiple files into:
   - Outlook (email attachment)
   - Microsoft Teams (file upload)
   - Windows Explorer or macOS Finder
   - Any app that accepts file drops

---

## Project Structure

```
src/
  extensions/
    fileDragBridge/
      FileDragBridgeCommandSet.ts       # SPFx command set: visibility, execute, opens dialog
      FileDragBridgeCommandSet.manifest.json
      createDialogHost.ts               # Creates a div host for the React dialog
      components/
        FileDragBridgeDialog.tsx       # Main dialog: list, fetch, cache, drag-and-drop
        FileDragBridgeDialog.types.ts   # IFileItemInput, IFileItemState, IDialogStrings
        FileDragBridgeDialog.module.scss
      services/
        fileCache.ts                   # In-memory file cache (keyed by web URL + server path)
      utils/
        mimeTypes.ts                   # Extension → MIME type for File objects
        dragUtils.ts                   # supportsDataTransferFile(), createDragGhost()
      loc/
        myStrings.d.ts
        en-us.js
        fr-fr.js
  index.ts
config/
  package-solution.json                # Solution and .sppkg config
sharepoint/
  assets/
    elements.xml                       # CustomAction registration (list/document library)
```

---

## Architecture (summary)

- **Command set** (`FileDragBridgeCommandSet.ts`): Listens to list view updates, shows/hides the command based on selection count, and on execute builds dialog props (items from `FileRef`, `FileLeafRef`, `ID`, etc.), creates a host div, and renders `FileDragBridgeDialog` with React.
- **Dialog** (`FileDragBridgeDialog.tsx`): Loads items from cache or fetches via `getFileByServerRelativePath`; manages Fluent UI `Selection` and `DetailsList` with a stable `setKey` so selection is preserved when items go from loading to ready; implements row-level drag using `DataTransfer.items.add(file)` and a custom drag ghost.
- **File cache** (`services/fileCache.ts`): FIFO cache (max 100 entries) keyed by `webAbsoluteUrl` + `serverRelativeUrl`; avoids re-downloading the same file when the dialog is closed and reopened.
- **Localization**: Strings are in `loc/en-us.js` and `loc/fr-fr.js`; the command set passes `getDialogStrings()` into the dialog; the command button title is set from `loc.PrepareDragDrop`.

---

## Configuration

- **Registration**: The extension is registered in [sharepoint/assets/elements.xml](sharepoint/assets/elements.xml) for list type `101` (document library) and `100` (custom list). Adjust or add `CustomAction` entries as needed for your lists.
- **Solution name / developer**: Edit [config/package-solution.json](config/package-solution.json) (e.g. `solution.name`, `developer`, `metadata`).
- **Locales**: Add or edit files under `src/extensions/fileDragBridge/loc/` and extend `myStrings.d.ts` and the command set’s `getDialogStrings()` accordingly.

---

## Browser Support

- **Edge / Chrome**: Full support for dragging multiple files.
- **Firefox**: The dialog shows a warning; single-file drag may work in some cases, but multi-file drag has known limitations with `DataTransfer` and `File` objects.

---

## License

MIT. See [LICENSE](LICENSE) if present.

---

## Author / Credits

- **Youssef El Garmit** – [Nemoura](https://nemoura.com)  
- Repository: [github.com/Youssef-El-Garmit/SPFx.FileDragBridge](https://github.com/Youssef-El-Garmit/SPFx.FileDragBridge)
