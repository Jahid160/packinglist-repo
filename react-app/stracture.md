# Customer Excel Splitter — Application Structure

This document explains the full codebase of the React app in `react-app/`: what every folder and file does,
how the files are connected, and the data flow from upload to downloaded Excel files.

---

## 1. Overview

**What the app does**

A fully client-side tool that splits an uploaded Excel packing list into per-customer Excel files.

- Reads an `.xlsx` / `.xls` file in the browser (nothing is uploaded to a server).
- Lets the user pick a sheet, a header row, and the customer column.
- Maps / renames / reorders / enables output columns for two different output files.
- Shows a live preview with the yellow header and total row.
- Produces:
  - **File 1** — one worksheet tab per selected customer (+ optional combined tabs + optional "all customers" first tab).
  - **File 2** — one worksheet with all selected customers.
- Remembers settings in `localStorage` and the last/named work in `IndexedDB`.

**Tech stack**

| Layer      | Technology                                        |
| ---------- | ------------------------------------------------- |
| UI         | React 18 (function components + hooks)            |
| Build/dev  | Vite 5 + `@vitejs/plugin-react`                   |
| Input read | `xlsx` (SheetJS) — parse uploaded workbook        |
| Output     | `exceljs` — write styled `.xlsx` files            |
| Settings   | `localStorage` (key `xsplit3`)                    |
| Saved work | `IndexedDB` (database `xsplit`, stores `w` full records + `m` metadata) |
| Styling    | Plain CSS (`styles.css`) with CSS variables       |

---

## 2. Folder & File Tree

```
react-app/
├─ index.html                  HTML shell, mounts #root, loads /src/main.jsx
├─ vite.config.js              Vite config (React plugin, relative base './')
├─ package.json                Dependencies + scripts (dev / build / preview)
├─ README.md                   Human quick-start + summary
├─ stracture.md                This document
└─ src/
   ├─ main.jsx                 React entry point → renders <App />
   ├─ App.jsx                  Central state + all orchestration logic
   ├─ styles.css               All styles, light/dark theme, responsive layout
   ├─ components/
   │  ├─ SavedWork.jsx         Saved-copy panel (save / load / delete / clear)
   │  ├─ Customers.jsx         Customer chip list + select all / none
   │  ├─ ColumnEditor.jsx      Column row editor (use, header, source, Σ, reorder)
   │  ├─ CombinedTabs.jsx      Combined customer-tab editor (File 1)
   │  ├─ TopLinesEditor.jsx    Editor for the title lines above the table
   │  ├─ Preview.jsx           Read-only HTML preview table
   │  └─ TabStrip.jsx          Mock of the File 1 worksheet tabs (tab-color preview)
   └─ lib/
      ├─ constants.js          Constants, column templates, defaults, settings helpers
      ├─ excel.js              Numbers, grouping, shared model, Excel writer
      └─ storage.js            Promise-based IndexedDB helpers
```

---

## 3. File-by-File Explanation

### Root files

| File               | Purpose                                                                                                  |
| ------------------ | -------------------------------------------------------------------------------------------------------- |
| `index.html`       | Static HTML shell. Has `<div id="root">` and `<script type="module" src="/src/main.jsx">`. No app logic.  |
| `vite.config.js`   | Adds the React JSX transform. `base: './'` makes the production build relocatable (works from any path). |
| `package.json`     | Names the project `packing-list-react`. Scripts: `dev`, `build`, `preview`. Declares runtime deps.       |
| `README.md`        | Short description, run instructions, and a mini structure summary.                                       |

### `src/main.jsx`

The browser entry point. Imports React, `createRoot`, `App`, and the global stylesheet, then mounts
`<App />` into `#root`. Its only job is bootstrapping.

### `src/App.jsx` — the brain of the app

Holds **all application state** and orchestrates everything. It is the only component that talks to the
libraries directly (`xlsx`, `exceljs`) and to storage. Its sections:

1. **File loading** — `openBuffer()` parses a workbook; `applySheet()` extracts headers + data rows,
   auto-detects the customer column, builds columns A/B and groups rows.
2. **Selected customers** — memoized `selectedNames`, derived `combinedAssignments`, `file1Options`.
3. **Persistence** — builds settings (`makeSettings`, `packColumns`), autosaves settings to `localStorage`,
   debounce-autosaves a "last" snapshot to IndexedDB.
4. **Saved work** — `refreshSaved`, `restoreRecord`, `saveCopy`, `loadCopy`, `deleteCopy`, `clearCurrent`.
5. **Preview** — builds a `preview` model from the current column/selection settings via `buildModel`.
6. **Downloads** — `buildFile()` builds a workbook with ExcelJS; `download()` triggers one or both files.
7. **Render** — lays out the six numbered cards (upload, customers, file-1 columns, file-2 columns,
   preview, download) and wires child components.

### `src/styles.css`

Global stylesheet: CSS custom properties for colors (with automatic dark mode via
`prefers-color-scheme`), card layout, grid-based column rows, chip styling, the white "paper" preview sheet,
saved-work rows, and a `@media (max-width:560px)` mobile adjustment. Also defines the `.sr` visually-hidden
utility used for accessible labels.

### `src/components/`

| Component            | Responsibility                                                                                       | Props used from `App` |
| -------------------- | ---------------------------------------------------------------------------------------------------- | --------------------- |
| `SavedWork.jsx`      | Named-copy panel. Two-click confirmations for replace/delete/clear with 3s timers. Local UI state.  | `items, saveMsg, canSave, onSave, onLoad, onDelete, onClear` |
| `Customers.jsx`      | Renders customer chips (name + row count) and select-all/none buttons.                               | `groups, selected, onToggle, onSelectAll, onSelectNone` |
| `ColumnEditor.jsx`   | One editable row per column: include checkbox, header text, source dropdown, Σ (sum) checkbox, ↑/↓.  | `columns, headers, onChange, label` |
| `CombinedTabs.jsx`   | Creates/edits combined tabs; chips let user pick ≥2 customers; customers used in another tab are hidden behind a "Hidden (n)" toggle and stay disabled until the user enables them; reorder. | `tabs, customers, onChange, onAdd` |
| `TopLinesEditor.jsx` | Edits the title block above the table (left / center / right, style, swap, reorder, add/delete).    | `lines, onChange` |
| `Preview.jsx`        | Renders the model as an HTML table: header row, a user-selectable number of body rows (default 60, or all), optional total row, and merged S.L NO. cells for File 2. | `empty, model, rowCount, mergeSerial` |

All components are **presentational**: they receive data + callbacks and never touch storage or Excel libs.

### `src/lib/`

#### `constants.js`

- Storage key (`xsplit3`), preview limits, which keys are numeric/decimal/summed-by-default.
- Column **templates**: `FILE1_COLUMNS` and `FILE2_COLUMNS` (`[key, defaultTitle]` pairs).
- `HEADER_PATTERNS`: regexes used to auto-match source columns by header text (e.g. `receiver`, `箱号`).
- `LINE_STYLES` / `LINE_STYLE_OPTIONS`: title-line font presets.
- Default title lines (`defaultTopFile1`, `defaultTopFile2`) and total rows (`defaultTotal1/2`).
- Pure helpers:
  - `loadSettings()` — read + parse `localStorage`.
  - `guessSource(key, headers)` — auto-pick a source (`#serial`, `#formula`, or `cN`) for a column.
  - `buildColumns()` — merge template + saved settings (labels, sources, order).
  - `packColumns()` — serialize columns back to header text / `#serial` / `#formula`.
  - `combinedTabName()`, `colName()`, `esc()`.

#### `excel.js`

The **Excel domain core** shared by preview and export:

- `toNumber`, `num` — parse numbers from values/text.
- `groupRows(dataRows, customerIndex)` — `Map<customerName, rowIndex[]>`.
- `firstTabColumns` — pluralizes the "customer" header for the all-customers tab.
- `totalLayout(sums)` — figures out where the TOTAL label sits.
- `buildModel(columns, rows, top, customer, total)` — **the single model** used for both preview and
  Excel: resolves each cell (serial / source column / qty×rate formula), computes sums, total layout,
  and title lines with `{customer}` substitution.
- `fmt` / `columnWarnings` — display formatting and validation messages.
- `colLetter`, `sheetName` — Excel helpers (A1 letters, 31-char unique sheet names).
- `textWidth` — CJK-aware column width estimation.
- `fillSheet(ws, m)` — writes a model into an ExcelJS worksheet (borders, yellow header/total, formula
  cells, number formats, frozen header row, column widths).
- `saveFile(filename, data)` — creates a Blob download link.

#### `storage.js`

Tiny IndexedDB wrapper: `openDb()` opens DB `xsplit` (version 2) with a `w` store for full records
(keyed by `id`) and an `m` store for lightweight metadata (no file buffer), migrating v1 data on upgrade.
It exposes `dbPut`, `dbGet`, `dbAllMeta`, `dbDel` as promises and is used for "last" autosave, named
copies, and the saved-work list (which reads `m` so file buffers are never loaded just to list names).

---

## 4. How the Files Connect (Import Graph)

```mermaid
graph TD
    HTML[index.html] --> MAIN[src/main.jsx]
    MAIN --> APP[src/App.jsx]
    MAIN --> CSS[src/styles.css]

    APP --> CONST[lib/constants.js]
    APP --> EXCEL[lib/excel.js]
    APP --> STORE[lib/storage.js]
    APP --> XLSX[xlsx]
    APP --> EXCELJS[exceljs]

    APP --> SAVED[components/SavedWork.jsx]
    APP --> CUST[components/Customers.jsx]
    APP --> COL[components/ColumnEditor.jsx]
    APP --> COMB[components/CombinedTabs.jsx]
    APP --> TOP[components/TopLinesEditor.jsx]
    APP --> PREV[components/Preview.jsx]

    COL --> CONST
    COMB --> CONST
    TOP --> CONST
    PREV --> CONST
    PREV --> EXCEL
    EXCEL --> CONST
```

**Rules of the architecture**

- `lib/` has **no React** — it is pure logic and is imported by both `App` and components.
- `App.jsx` is the **only** file that imports `xlsx`, `exceljs`, and `storage.js`.
- Components import only from `lib/constants.js` (labels/defaults) and `lib/excel.js` (formatting/model).
- Data always flows **down** as props; events flow **up** as callbacks.

---

## 5. Component Hierarchy

```mermaid
graph TD
    App --> SavedWork
    App --> Card1["Card 1: Upload"]
    App --> Card2["Card 2: Customers"]
    Card2 --> Customers
    App --> Card3["Card 3: File 1 columns"]
    Card3 --> CombinedTabs
    Card3 --> ColumnEditorA["ColumnEditor (A)"]
    App --> Card4["Card 4: File 2 columns"]
    Card4 --> ColumnEditorB["ColumnEditor (B)"]
    App --> Card5["Card 5: Preview"]
    Card5 --> TopLinesEditor
    Card5 --> Preview
    App --> Card6["Card 6: Download"]
```

---

## 6. Data Flow

### 6.1 Upload → grouping → preview → download

```mermaid
flowchart TD
    U[User picks .xlsx/.xls] --> R[App.handleFileChange]
    R --> AB[file.arrayBuffer]
    AB --> OB[openBuffer: XLSX.read]
    OB --> AS[applySheet]
    AS --> SJ[sheet_to_json header:1]
    SJ --> H[headers + dataRows]
    AS --> BCA[buildColumns FILE1 → colsA]
    AS --> BCB[buildColumns FILE2 → colsB]
    AS --> GR[groupRows → groups Map]
    GR --> SEL[selected Set]

    SEL --> PV[buildModel → preview model]
    PV --> PREV[Preview table]

    SEL --> DL[download]
    DL --> BF[buildFile]
    BF --> MODELS[buildModel per tab]
    MODELS --> FS[fillSheet ExcelJS]
    FS --> XWB[wb.xlsx.writeBuffer]
    XWB --> SF[saveFile Blob download]
```

### 6.2 Persistence flow

```mermaid
flowchart TD
    S[State change] --> MS[makeSettings + packColumns]
    MS --> LS[(localStorage: xsplit3)]
    S --> DEB[debounce 500ms]
    DEB --> SNAP[snapshot with file buffer]
    SNAP --> LAST[(IndexedDB id=last)]
    SNAP2[Named save] --> PUT[(IndexedDB id=s:name)]
    LAST -. reload restore .-> REST[restoreRecord]
    PUT -. load .-> REST
```

---

## 7. Data Model

### Column object (per output column)

```js
{
  key: 'amount',        // stable template key
  label: 'Amount (TK.)',// user-editable header text
  on: true,             // include in output
  src: 'c9',            // 'cN' = source column N, '#serial', '#formula', or ''
  sum: true             // include in TOTAL row (Σ)
}
```

### Combined tab

```js
{ id: 'uuid', name: '', nameEdited: false, customers: ['Name A', 'Name B'] }
```

### Preview / export model (from `buildModel`)

```js
{
  cols,     // ticked columns
  body,     // array of rows → array of { v, formula? }
  sums,     // per-column totals (null when not summed)
  qi, ri,   // indexes of qty and rate (for the qty×rate formula)
  total,    // { on, label }
  layout,   // { start, end } for the TOTAL label cell
  top       // title lines with {customer} substituted
}
```

### Saved record (IndexedDB)

```js
{ id, name, ts, fname, buf, sheet, hrow, ccol, sel, S }
// S = makeSettings(): A, B, topA/B, totA/B, sort, firstOn, firstName, file1TabColor, combined
```

---

## 8. The Two Output Files

| | File 1 — "customer tabs" | File 2 — "all customers" |
| --- | --- | --- |
| Columns template | `FILE1_COLUMNS` (`colsA`) | `FILE2_COLUMNS` (`colsB`, adds mobile + attrs) |
| Layout | optional "all customers" first tab; combined tabs; one tab per remaining customer | single sheet `All Customers` |
| Title lines | `topA` | `topB` |
| Total row | `totA` (on by default) | `totB` (off by default) |
| Row order | grouped by customer if `sort` is on | grouped by customer if `sort` is on; grouped by S.L NO. instead when that option is ticked |

File name pattern:

- File 1 → `"<base> - customer tabs.xlsx"`
- File 2 → `"<base> - all customers.xlsx"`

---

## 9. Key Functions Cheat-Sheet

| Function | File | Role |
| --- | --- | --- |
| `applySheet` | `App.jsx` | Turn a parsed worksheet into headers, rows, columns, groups |
| `buildColumns` | `constants.js` | Merge template + saved settings into column objects |
| `packColumns` | `constants.js` | Serialize columns back to saveable header text / markers |
| `groupRows` | `excel.js` | Group row indexes by customer name |
| `buildModel` | `excel.js` | Build the shared preview/export model |
| `fillSheet` | `excel.js` | Write a model into an ExcelJS worksheet with styling |
| `saveFile` | `excel.js` | Trigger the browser download |
| `buildFile` | `App.jsx` | Assemble the whole workbook for File 1 or File 2 |
| `snapshot` / `restoreRecord` | `App.jsx` | Save/load the complete working state |
| `dbPut/dbGet/dbAllMeta/dbDel` | `storage.js` | IndexedDB CRUD |

---

## 10. Running the App

```bash
cd react-app
npm install
npm run dev      # dev server (usually http://localhost:5173)
npm run build    # production build → react-app/dist/
npm run preview  # serve the production build
```
