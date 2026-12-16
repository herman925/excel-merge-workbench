# Excel Merge Workbench

Excel Merge Workbench is a browser-based utility for combining data from multiple Excel workbooks into a single UTF-8 CSV sheet—100% client-side in your browser. It supports selecting worksheets and header rows per file, aligning rows by key column, previewing detected headers, mapping source columns into a unified schema, rearranging output columns, and saving reusable merge setups.

**Live app:** https://herman925.github.io/excel-merge-workbench/

## Features

- Import **2–10 Excel files** in `.xlsx` and `.xls` formats (with password-protected workbook detection).
- Select the worksheet, header row (locally or globally via **Apply to All**), and shared **Key Column** for accurate row matching.
- Preview all detected columns per workbook and tweak header row numbers interactively before mapping.
- **Auto Map** matching columns, map differently named columns (such as `Score`, `Final_Score`, and `Term1_Score`) into a unified output schema, and control double/incomplete mapping behavior.
- Rename and reorder output columns via multi-select drag-and-drop before generating the output.
- Review processing stats, a 10-row data preview, **Unmapped Columns Report**, and **Duplicate Rows Report**, then download as **CSV (UTF-8 with BOM)** for clean Unicode/CJK support in Excel.
- **Save & reuse merge setups**: export the current configuration (files by name, worksheets, key columns, column mappings, options) as a JSON file, or keep it as a local preset. Loading a preset or importing a JSON config opens a guided **Restore Merge Setup** modal that re-points files from disk, re-links columns by name automatically, and marks anything that no longer matches as *pending*.
- Large merges are guarded: above ~1.5M total rows you get a clear error instead of the browser tab running out of memory.

## Walkthrough & Screenshots

1. **Select Files** — Drop or browse 2–10 `.xlsx`/`.xls` workbooks; Excel Merge Workbench reads every sheet name in-browser and lets you re-select or re-parse updated files from disk.

   ![Step 1: Select Excel Files](docs/screenshots/01-select-files.png)

2. **Choose Worksheets & Key Column** — Apply a worksheet and header row across all files at once or tune each workbook individually (such as Row 2 when Row 1 is a title banner), then choose a shared key column (`Student_ID`) to align records accurately.

   ![Step 2: Choose Worksheets and Key Column](docs/screenshots/02-choose-worksheets.png)

3. **Preview Detected Columns** — Inspect detected column badges per workbook and adjust header row numbers interactively before mapping.

   ![Step 3: Preview Detected Columns](docs/screenshots/03-preview-columns.png)

4. **Map Columns** — Use **Auto Map** to align matching headers automatically, then map renamed variants (`Score`, `Final_Score`, `Term1_Score`) into a unified output schema with completeness validation.

   ![Step 4: Map Columns](docs/screenshots/04-map-columns.png)

5. **Rearrange Columns** — Rename final output headers and Ctrl/Cmd- or Shift-click to drag and reorder multiple columns together before generating the CSV.

   ![Step 5: Rearrange Columns](docs/screenshots/05-rearrange-columns.png)

6. **Results & Export** — Review processing stats, preview merged rows (including full Unicode / CJK characters), inspect excluded unmapped columns, and download a UTF-8 CSV with BOM.

   ![Step 6: Combined Results and UTF-8 CSV Export](docs/screenshots/06-results.png)

7. **Saved Presets & Export / Import Config** — Save a merge setup as a local preset or export it as JSON, then reload or import it later to re-point updated `.xlsx` files from disk without reconfiguring mappings.

   ![Step 7: Restore Merge Setup from Saved Preset or Exported Config](docs/screenshots/07-presets-restore.png)

## Tech stack

- Vite
- React
- TypeScript
- Tailwind CSS
- shadcn/ui
- `xlsx`

## Local development

Requirements:

- Node.js 18+
- npm

Start the app locally:

```sh
npm install
npm run dev
```

Run the test suite (pure Node — bundles the real modules, exercises merge + config round-trips and hostile inputs):

```sh
npm test
```

Build for production:

```sh
npm run build
```

Preview the production build locally:

```sh
npm run preview
```

## Project structure

- `src/components` contains the main Excel combiner workflow UI.
- `src/lib` contains the Excel processing and utility logic.
- `src/pages` contains route-level pages.
- `docs/screenshots` contains the README walkthrough screenshots.

## Notes

- This repository is maintained as a standard Vite/React project.
