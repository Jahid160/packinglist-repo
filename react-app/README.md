# Customer Excel Splitter — React version

This is a React + Vite conversion of the original vanilla HTML/CSS/JS app in the parent folder. The original
files (`index.html`, `app.js`, `style.css`, `vendor/`) are untouched.

## Run it

```bash
cd react-app
npm install
npm run dev
```

Open the URL that Vite prints (usually http://localhost:5173).

To create a static production build:

```bash
npm run build
npm run preview
```

The build output goes to `react-app/dist/`.

## What it does

- Reads an uploaded `.xlsx` / `.xls` packing list in the browser; nothing is uploaded anywhere.
- Lets you pick the sheet, header row and customer column.
- Maps, renames, reorders and enables/disables output columns for both files.
- Shows a live preview of the packing list sheet with the yellow header and total row. Choose how many rows
  to show (or all rows).
- File 2 can merge repeated S.L NO. cells: adjacent rows that share the same serial number show it once,
  while each product row stays separate. Optionally group File 2 rows by S.L NO. so rows with the same serial
  from different customers are pulled together into one merged block.
- File 1: one tab per selected customer, with optional **combined customer tabs** (2 or more customers in one
  tab). Customers combined in one tab no longer get individual tabs.
- Exports:
  - File 1: one tab per selected customer plus an optional first tab with all customers.
  - File 2: all selected customers in one sheet.
- Edits the top title lines (left / center / right, style, order) per file.
- Remembers settings in `localStorage` and last work / named copies in IndexedDB.
  (The storage keys are the same as the original app, so existing saved settings carry over.)

## Project structure

```
react-app/
├─ index.html
├─ vite.config.js
├─ package.json
└─ src/
   ├─ main.jsx              React entry point
   ├─ App.jsx               app state, upload, grouping, preview, downloads, saved work
   ├─ styles.css            same styling as the original style.css
   ├─ components/
   │  ├─ ColumnEditor.jsx   column mapping rows (use, header, source, Σ, reorder)
   │  ├─ CombinedTabs.jsx   combined customer tabs for File 1
   │  ├─ Customers.jsx      customer chips + select all/none
   │  ├─ Preview.jsx        packing-list preview table
   │  ├─ SavedWork.jsx      named saved copies, load/delete/clear
   │  └─ TopLinesEditor.jsx top title line editor
   └─ lib/
      ├─ constants.js       column templates, header patterns, defaults
      ├─ excel.js           shared model, formatting and Excel (ExcelJS) writer
      └─ storage.js         IndexedDB helpers
```

Dependencies: `react`, `react-dom`, `xlsx`, `exceljs`, with `vite` and `@vitejs/plugin-react` for development/build.
