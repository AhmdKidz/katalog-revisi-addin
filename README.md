# Resource Catalog Classification Review (Excel Office.js Add-in)

An Office.js task pane add-in for Microsoft Excel Online and Excel Desktop that validates 3-level resource catalog classifications against a master taxonomy sheet (`Master_Level`), suggests Level 3 matches, highlights edited cells, relocates corrected rows into their matching groups, and writes an audit trail to a `Log` sheet.

![Katalog Revisi Add-in Demo](./docs/brag-preview.gif)

Watch or download the full 1080p launch film with audio: [docs/launch-film-1080p.mp4](./docs/launch-film-1080p.mp4)

> **Privacy Note:** Workbook files and real catalog spreadsheets are excluded via `.gitignore` and never committed to this repository. *(The task pane UI and sheet labels are localized in Indonesian for catalog review teams.)*

---

## How It Works

1. **Header & Row Sync:** Automatically detects column headers on the active worksheet and reads the currently selected row into the **Koreksi Klasifikasi** task pane.
2. **Master Taxonomy Validation:** Checks `Level 1`, `Kode Level 2`, `Level 2`, and `Level 3` against `Master_Level` (supporting up to 20,000 master rows) and generates Level 3 suggestions from product names.
3. **Inline Correction & Combobox Filtering:** Updates `Level 1` through `Level 3`, `Nama Produk / Pekerjaan`, and `Spesifikasi` with searchable dropdowns, automatically pairing `Kode Level 2` when `Level 2` changes.
4. **Visual Audit & Auto-Relocation:** Clicking **Simpan koreksi** writes edits back to Excel, fills changed cells in yellow (`#FFFF00`), saves notes to the `Catatan Koreksi` column, and moves the row into its matching taxonomy group (with an optional follow-screen toggle).
5. **Automated Audit Log:** Appends timestamp, sheet name, start/end row numbers, action type, old/new values, final taxonomy path, and notes to the `Log` sheet.

---

## Hosting (Cloudflare Pages)

| Setting | Value |
| :--- | :--- |
| Production branch | `main` |
| Framework preset | `None` |
| Build command | *(empty)* |
| Build output directory | `public` |

Default add-in manifest URL: `https://katalog-revisi-addin.pages.dev/`. Update `manifest.xml` if deploying to a different domain.

---

## Local Development & Testing

### Run unit tests
```bash
npm test
```

### Sideload locally over HTTPS
```bash
npx office-addin-dev-certs install
node server.mjs
```
Then upload `manifest-localhost.xml` in Excel Online (**Insert -> Add-ins -> Upload My Add-in**) or via a Shared Folder Catalog in Excel Desktop.
