import { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_FIRST_TAB,
  DEFAULT_FIRST_TAB_COLOR,
  FILE1_COLUMNS,
  FILE2_COLUMNS,
  HEADER_PATTERNS,
  NUMERIC_KEYS,
  STORAGE_KEY,
  buildColumns,
  combinedTabName,
  defaultFormula,
  defaultTopFile1,
  defaultTopFile2,
  defaultTotal1,
  defaultTotal2,
  loadSettings,
  packColumns,
} from './lib/constants.js';
import {
  amountFormulaPreview,
  buildModel,
  columnWarnings,
  fillSheet,
  firstTabColumns,
  groupRows,
  hasDoubleDot,
  normalizeDoubleDots,
  orderBySerial,
  saveFile,
  sheetName as makeSheetName,
} from './lib/excel.js';
import {
  dbAllMeta,
  dbDel,
  dbGet,
  dbPut,
  fileKeyFor,
  loadFileProfile,
  saveFileProfile,
} from './lib/storage.js';
import ColumnEditor from './components/ColumnEditor.jsx';
import CombinedTabs from './components/CombinedTabs.jsx';
import Customers from './components/Customers.jsx';
import TopLinesEditor from './components/TopLinesEditor.jsx';
import Preview from './components/Preview.jsx';
import SavedWork from './components/SavedWork.jsx';
import TabStrip from './components/TabStrip.jsx';

const INITIAL_SETTINGS = loadSettings();

function SectionHeader({ id, title, open, controls, onToggle }) {
  return (
    <h2 id={id} className="card-head">
      <span>{title}</span>
      <button
        type="button"
        className="sec-toggle"
        aria-expanded={open}
        aria-controls={controls}
        aria-label={open ? 'Collapse ' + title + ' section' : 'Expand ' + title + ' section'}
        title={open ? 'Collapse' : 'Expand'}
        onClick={onToggle}
      >
        {open ? '▾' : '▸'}
      </button>
    </h2>
  );
}

export default function App() {
  const [workbook, setWorkbook] = useState(null);
  const [fileBuffer, setFileBuffer] = useState(null);
  const [fileBase, setFileBase] = useState('file');
  const [fileKey, setFileKey] = useState('');
  const [sheetName, setSheetName] = useState('');
  const [headerRow, setHeaderRow] = useState(1);
  const [headers, setHeaders] = useState([]);
  const [dataRows, setDataRows] = useState([]);
  const [dotFixes, setDotFixes] = useState([]);
  const [customerCol, setCustomerCol] = useState(0);
  const [groups, setGroups] = useState(new Map());
  const [selected, setSelected] = useState(new Set());
  const [colsA, setColsA] = useState([]);
  const [colsB, setColsB] = useState([]);
  const [topA, setTopA] = useState(INITIAL_SETTINGS.topA || defaultTopFile1());
  const [topB, setTopB] = useState(INITIAL_SETTINGS.topB || defaultTopFile2());
  const [totA, setTotA] = useState(INITIAL_SETTINGS.totA || defaultTotal1());
  const [totB, setTotB] = useState(INITIAL_SETTINGS.totB || defaultTotal2());
  const [formulaA, setFormulaA] = useState(INITIAL_SETTINGS.formulaA || defaultFormula());
  const [formulaB, setFormulaB] = useState(INITIAL_SETTINGS.formulaB || defaultFormula());
  const [sort, setSort] = useState(INITIAL_SETTINGS.sort !== false);
  const [firstOn, setFirstOn] = useState(INITIAL_SETTINGS.firstOn !== false);
  const [firstName, setFirstName] = useState(INITIAL_SETTINGS.firstName || DEFAULT_FIRST_TAB);
  const [firstTabColor, setFirstTabColor] = useState(
    INITIAL_SETTINGS.firstTabColor !== undefined ? INITIAL_SETTINGS.firstTabColor : DEFAULT_FIRST_TAB_COLOR,
  );
  const [file1TabColor, setFile1TabColor] = useState(INITIAL_SETTINGS.file1TabColor || '');
  const [autoFitA, setAutoFitA] = useState(INITIAL_SETTINGS.autoFitA !== false);
  const [colWidthA, setColWidthA] = useState(INITIAL_SETTINGS.colWidthA ?? DEFAULT_COL_WIDTH);
  const [autoFitB, setAutoFitB] = useState(INITIAL_SETTINGS.autoFitB !== false);
  const [colWidthB, setColWidthB] = useState(INITIAL_SETTINGS.colWidthB ?? DEFAULT_COL_WIDTH);
  const [combinedTabs, setCombinedTabs] = useState(
    Array.isArray(INITIAL_SETTINGS.combined) ? INITIAL_SETTINGS.combined : [],
  );
  const [previewFile, setPreviewFile] = useState(1);
  const [previewCustomer, setPreviewCustomer] = useState('');
  const [previewSearch, setPreviewSearch] = useState('');
  const [mergeSerial, setMergeSerial] = useState(INITIAL_SETTINGS.mergeSerial !== false);
  const [groupSerial, setGroupSerial] = useState(!!INITIAL_SETTINGS.groupSerial);
  const [busy, setBusy] = useState(false);
  const [info, setInfo] = useState({
    text: 'File data stays in your browser. Nothing is uploaded anywhere.',
    error: false,
  });
  const [msg, setMsg] = useState({ text: '', error: false });
  const [saveMsg, setSaveMsg] = useState('');
  const [savedItems, setSavedItems] = useState([]);

  const settingsRef = useRef(INITIAL_SETTINGS);
  const autosaveTimer = useRef(null);
  const suppressAutosave = useRef(false);

  // ---------- file loading ----------
  function openBuffer(buf, name, key) {
    const wb = XLSX.read(buf, { type: 'array', cellDates: true });
    if (!wb.SheetNames.length) throw new Error('No sheets');
    setWorkbook(wb);
    setFileBuffer(buf);
    setFileBase(name);
    setFileKey(key || '');
    return wb;
  }

  function applySheet(wb, requestedSheet, hrow, restore) {
    if (!wb) return;
    const sn = wb.Sheets[requestedSheet] ? requestedSheet : wb.SheetNames[0];
    const a = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: true });
    const hr = Math.max(1, +hrow || 1) - 1;
    const H = (a[hr] || []).map((v, i) => String(v).replace(/\s+/g, ' ').trim() || 'Column ' + (i + 1));
    const R0 = a.slice(hr + 1).filter((r) => r.some((v) => v !== '' && v != null));
    let R = R0;
    const appliedFixes = [];
    const fixes = restore && Array.isArray(restore.dots) ? restore.dots : [];
    for (const f of fixes) {
      if (!Array.isArray(f)) continue;
      const ri = +f[0];
      const ci = +f[1];
      if (!Number.isInteger(ri) || !Number.isInteger(ci) || !R0[ri] || ci < 0 || ci >= R0[ri].length) continue;
      if (!appliedFixes.length) R = R0.map((r) => r.slice());
      R[ri][ci] = f[2];
      appliedFixes.push([ri, ci, f[2]]);
    }
    const detected = H.findIndex((h) => HEADER_PATTERNS.customer.test(h));
    let ci = -1;
    if (restore && restore.ccol !== undefined) ci = H.indexOf(restore.ccol);
    if (ci < 0) ci = detected >= 0 ? detected : 0;

    setHeaders(H);
    setDataRows(R);
    setDotFixes(appliedFixes);
    setCustomerCol(ci);
    setSheetName(sn);
    setColsA(buildColumns(FILE1_COLUMNS, 'A', H, settingsRef.current));
    setColsB(buildColumns(FILE2_COLUMNS, 'B', H, settingsRef.current));

    const g = groupRows(R, ci);
    setGroups(g);
    setSelected(restore && restore.sel ? new Set(restore.sel.filter((n) => g.has(n))) : new Set(g.keys()));

    if (!H.length) setInfo({ text: 'This sheet looks empty. Try another sheet or header row.', error: true });
    else
      setInfo({
        text:
          R.length + ' data rows, ' + H.length + ' columns found.' + (detected < 0 ? ' Pick the customer column in step 2.' : ''),
        error: false,
      });
  }

  async function handleFileChange(e) {
    const f = e.target.files && e.target.files[0];
    if (!f) return;
    setInfo({ text: 'Reading ' + f.name + '…', error: false });
    try {
      const buf = await f.arrayBuffer();
      const key = fileKeyFor(f.name, f.size);
      const profile = loadFileProfile(key);
      const wb = openBuffer(buf, f.name.replace(/\.[^.]+$/, ''), key);
      if (profile && profile.S) {
        const st = profile.S;
        applySettings(st);
        const hr = Math.max(1, +profile.hrow || headerRow || 1);
        setHeaderRow(hr);
        applySheet(wb, profile.sheet || wb.SheetNames[0], hr, {
          ccol: profile.ccol,
          sel: profile.sel,
          dots: profile.dots || [],
        });
      } else {
        applySheet(wb, wb.SheetNames[0], headerRow);
      }
    } catch {
      setInfo({ text: 'Could not read this file. Make sure it is an .xlsx or .xls Excel file.', error: true });
    }
  }

  function handleSheetChange(e) {
    const sn = e.target.value;
    setSheetName(sn);
    if (workbook) applySheet(workbook, sn, headerRow);
  }

  function handleHeaderRowChange(e) {
    const value = e.target.value;
    setHeaderRow(value);
    if (workbook) applySheet(workbook, sheetName, value);
  }

  function handleCustomerColumnChange(e) {
    const ci = +e.target.value || 0;
    setCustomerCol(ci);
    const g = groupRows(dataRows, ci);
    setGroups(g);
    setSelected(new Set(g.keys()));
  }

  // ---------- selected customers ----------
  const selectedNames = useMemo(
    () => [...groups.keys()].filter((n) => selected.has(n)),
    [groups, selected],
  );

  // Valid combined tabs: only tabs with at least two still-selected customers.
  const combinedAssignments = useMemo(
    () =>
      combinedTabs
        .map((tab) => {
          const customers = tab.customers.filter((n) => selected.has(n) && groups.has(n));
          return { tab, customers, name: combinedTabName(tab, customers) };
        })
        .filter((a) => a.customers.length >= 2),
    [combinedTabs, selected, groups],
  );

  const file1Options = useMemo(() => {
    const opts = [];
    if (firstOn) opts.push({ value: '*', label: 'First tab: all customers' });
    combinedAssignments.forEach((a) => opts.push({ value: 'combine:' + a.tab.id, label: 'Combined: ' + a.name }));
    const inCombined = new Set(combinedAssignments.flatMap((a) => a.customers));
    selectedNames.forEach((n) => {
      if (!inCombined.has(n)) opts.push({ value: n, label: n });
    });
    return opts;
  }, [firstOn, combinedAssignments, selectedNames]);

  const file1OptionKey = file1Options.map((o) => o.value).join('\u0001');

  // The actual worksheet tabs File 1 will write, in order, for the tab-color preview.
  const file1Tabs = useMemo(() => {
    const list = [];
    if (firstOn) list.push({ key: '*', name: firstName || 'All customers', color: firstTabColor });
    combinedAssignments.forEach((a) =>
      list.push({ key: 'combine:' + a.tab.id, name: a.name, color: file1TabColor }),
    );
    const inCombined = new Set(combinedAssignments.flatMap((a) => a.customers));
    selectedNames.forEach((n) => {
      if (!inCombined.has(n)) list.push({ key: n, name: n, color: file1TabColor });
    });
    return list;
  }, [firstOn, firstName, firstTabColor, file1TabColor, combinedAssignments, selectedNames]);

  const matchedPreviewOptions = useMemo(() => {
    const q = previewSearch.trim().toLowerCase();
    if (!q) return file1Options;
    return file1Options.filter((o) => o.label.toLowerCase().includes(q));
  }, [file1Options, previewSearch]);

  const previewOptions = useMemo(() => {
    if (matchedPreviewOptions.some((o) => o.value === previewCustomer)) return matchedPreviewOptions;
    const current = file1Options.find((o) => o.value === previewCustomer);
    return current ? [current, ...matchedPreviewOptions] : matchedPreviewOptions;
  }, [matchedPreviewOptions, file1Options, previewCustomer]);

  function handlePreviewSearch(e) {
    const q = e.target.value;
    setPreviewSearch(q);
    const query = q.trim().toLowerCase();
    if (!query) return;
    const matches = file1Options.filter((o) => o.label.toLowerCase().includes(query));
    if (matches.length && !matches.some((o) => o.value === previewCustomer)) {
      setPreviewCustomer(matches[0].value);
    }
  }

  useEffect(() => {
    if (!file1Options.some((o) => o.value === previewCustomer)) {
      setPreviewCustomer(file1Options[0]?.value || '');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [file1OptionKey]);

  function toggleCustomer(name, checked) {
    setSelected((prev) => {
      const next = new Set(prev);
      if (checked) next.add(name);
      else next.delete(name);
      return next;
    });
  }

  function addCombinedTab() {
    const id =
      typeof crypto !== 'undefined' && crypto.randomUUID
        ? crypto.randomUUID()
        : 'ct' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
    setCombinedTabs((prev) => [...prev, { id, name: '', nameEdited: false, customers: [] }]);
  }

  function allIndexes() {
    const idx = selectedNames.flatMap((n) => groups.get(n) || []);
    if (!sort) idx.sort((a, b) => a - b);
    return idx;
  }

  const allRows = () => allIndexes().map((i) => dataRows[i]);
  const customerRows = (n) => (groups.get(n) || []).map((i) => dataRows[i]);

  // File 2 can be reordered so rows with the same S.L NO. sit together,
  // which lets the serial cell merge across customers as well.
  function serialSrcIndex(columns) {
    const c = columns.find((x) => x.key === 'serial' && x.on);
    if (!c || !c.src || c.src[0] !== 'c') return -1;
    const i = +c.src.slice(1);
    return Number.isInteger(i) && i >= 0 ? i : -1;
  }
  const serialSrcB = serialSrcIndex(colsB);
  const file2Rows = () => {
    const rows = allIndexes().map((i) => dataRows[i]);
    return groupSerial && serialSrcB >= 0 ? orderBySerial(rows, serialSrcB) : rows;
  };

  // ---------- persistence ----------
  function applySettings(st) {
    settingsRef.current = st;
    setTopA(st.topA || defaultTopFile1());
    setTopB(st.topB || defaultTopFile2());
    setTotA(st.totA || defaultTotal1());
    setTotB(st.totB || defaultTotal2());
    setFormulaA(st.formulaA || defaultFormula());
    setFormulaB(st.formulaB || defaultFormula());
    setSort(st.sort !== false);
    setFirstOn(st.firstOn !== false);
    setFirstName(st.firstName || DEFAULT_FIRST_TAB);
    setFirstTabColor(st.firstTabColor !== undefined ? st.firstTabColor : DEFAULT_FIRST_TAB_COLOR);
    setFile1TabColor(st.file1TabColor || '');
    setAutoFitA(st.autoFitA !== false);
    setColWidthA(st.colWidthA ?? DEFAULT_COL_WIDTH);
    setAutoFitB(st.autoFitB !== false);
    setColWidthB(st.colWidthB ?? DEFAULT_COL_WIDTH);
    setCombinedTabs(Array.isArray(st.combined) ? st.combined : []);
    setMergeSerial(st.mergeSerial !== false);
    setGroupSerial(!!st.groupSerial);
  }

  function makeSettings() {
    return {
      A: packColumns(colsA, headers),
      B: packColumns(colsB, headers),
      topA,
      topB,
      totA,
      totB,
      formulaA,
      formulaB,
      sort,
      firstOn,
      firstName,
      firstTabColor,
      file1TabColor,
      autoFitA,
      colWidthA,
      autoFitB,
      colWidthB,
      combined: combinedTabs,
      mergeSerial,
      groupSerial,
    };
  }

  function snapshot(id, name) {
    return {
      id,
      name,
      ts: Date.now(),
      fileKey,
      fname: fileBase,
      buf: fileBuffer,
      sheet: sheetName,
      hrow: headerRow,
      ccol: headers[customerCol],
      sel: [...selected],
      dots: dotFixes,
      S: JSON.parse(JSON.stringify(makeSettings())),
    };
  }

  useEffect(() => {
    if (!headers.length) return;
    const s = makeSettings();
    settingsRef.current = s;
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(s));
    } catch {
      /* storage may be blocked */
    }
    if (fileKey) {
      saveFileProfile(fileKey, {
        sheet: sheetName,
        hrow: headerRow,
        ccol: headers[customerCol],
        sel: [...selected],
        dots: dotFixes,
        S: s,
      });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    fileKey,
    sheetName,
    headerRow,
    customerCol,
    selected,
    dotFixes,
    colsA,
    colsB,
    topA,
    topB,
    totA,
    totB,
    formulaA,
    formulaB,
    sort,
    firstOn,
    firstName,
    firstTabColor,
    file1TabColor,
    autoFitA,
    colWidthA,
    autoFitB,
    colWidthB,
    headers,
    combinedTabs,
    mergeSerial,
    groupSerial,
  ]);

  useEffect(() => {
    if (!fileBuffer || suppressAutosave.current) return;
    clearTimeout(autosaveTimer.current);
    autosaveTimer.current = setTimeout(() => {
      dbPut(snapshot('last', '')).catch(() => {});
    }, 500);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    fileBuffer,
    fileKey,
    sheetName,
    headerRow,
    customerCol,
    selected,
    dotFixes,
    colsA,
    colsB,
    topA,
    topB,
    totA,
    totB,
    formulaA,
    formulaB,
    sort,
    firstOn,
    firstName,
    firstTabColor,
    file1TabColor,
    autoFitA,
    colWidthA,
    autoFitB,
    colWidthB,
    combinedTabs,
    mergeSerial,
    groupSerial,
  ]);

  // ---------- saved work ----------
  async function refreshSaved() {
    try {
      const all = await dbAllMeta();
      setSavedItems(all.filter((r) => r.id !== 'last').sort((x, y) => y.ts - x.ts));
    } catch {
      setSavedItems([]);
    }
  }

  function restoreRecord(r) {
    const wb = openBuffer(r.buf, r.fname, r.fileKey || fileKeyFor(r.fname, r.buf && r.buf.byteLength));
    const st = r.S || {};
    applySettings(st);
    setHeaderRow(r.hrow);
    applySheet(wb, r.sheet, r.hrow, { ccol: r.ccol, sel: r.sel, dots: r.dots || [] });
  }

  async function saveCopy(name, force) {
    if (!fileBuffer) return { ok: false };
    const n = (name || '').trim() || fileBase + ' ' + new Date().toLocaleDateString();
    const id = 's:' + n.toLowerCase();
    try {
      if (!force && (await dbGet(id))) {
        setSaveMsg('A copy named "' + n + '" already exists.');
        return { needsConfirm: true };
      }
      await dbPut(snapshot(id, n));
      setSaveMsg('Saved: ' + n);
      refreshSaved();
      return { ok: true };
    } catch {
      setSaveMsg('Could not save in this browser. Storage may be full or blocked.');
      return { ok: false };
    }
  }

  async function loadCopy(id) {
    try {
      const r = await dbGet(id);
      if (!r) {
        setSaveMsg('That saved copy no longer exists.');
        refreshSaved();
        return;
      }
      restoreRecord(r);
      setSaveMsg('Loaded: ' + r.name);
    } catch {
      setSaveMsg('Could not load this saved copy. The file inside it may be damaged.');
    }
  }

  async function deleteCopy(id) {
    try {
      await dbDel(id);
    } catch {
      setSaveMsg('Could not delete this saved copy.');
    }
    refreshSaved();
  }

  async function clearCurrent() {
    suppressAutosave.current = true;
    clearTimeout(autosaveTimer.current);
    try {
      await dbDel('last');
    } catch {
      /* ignore */
    }
    location.reload();
  }

  useEffect(() => {
    refreshSaved();
    let cancelled = false;
    (async () => {
      try {
        const r = await dbGet('last');
        if (r && r.buf && !cancelled) {
          restoreRecord(r);
          setSaveMsg('Restored your last work: ' + r.fname);
        }
      } catch {
        if (!cancelled) setSaveMsg('Could not restore your last work. Upload the file again.');
      }
    })();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // ---------- numeric double-dot issues ----------
  const numericSourceCols = useMemo(() => {
    const set = new Set();
    const addMapped = (cols) =>
      cols.forEach((c) => {
        if (NUMERIC_KEYS.includes(c.key) && c.src && c.src[0] === 'c') {
          const i = +c.src.slice(1);
          if (Number.isInteger(i) && i >= 0) set.add(i);
        }
      });
    addMapped(colsA);
    addMapped(colsB);
    headers.forEach((h, i) => {
      if (NUMERIC_KEYS.some((k) => HEADER_PATTERNS[k] && HEADER_PATTERNS[k].test(h))) set.add(i);
    });
    return [...set];
  }, [colsA, colsB, headers]);

  const dotIssueCount = useMemo(() => {
    if (!numericSourceCols.length) return 0;
    let count = 0;
    for (const row of dataRows) {
      for (const ci of numericSourceCols) {
        if (hasDoubleDot(row[ci])) count++;
      }
    }
    return count;
  }, [dataRows, numericSourceCols]);

  function handleFixDoubleDots() {
    if (!numericSourceCols.length) return;
    let fixed = 0;
    const added = [];
    const next = dataRows.map((row, ri) => {
      let copy = null;
      for (const ci of numericSourceCols) {
        const v = row[ci];
        if (!hasDoubleDot(v)) continue;
        if (!copy) copy = row.slice();
        const nv = normalizeDoubleDots(v);
        copy[ci] = nv;
        added.push([ri, ci, nv]);
        fixed++;
      }
      return copy || row;
    });
    if (!fixed) return;
    const byCell = new Map(dotFixes.map((f) => [f[0] + ':' + f[1], f]));
    added.forEach((f) => byCell.set(f[0] + ':' + f[1], f));
    setDotFixes([...byCell.values()]);
    setDataRows(next);
    setInfo({
      text: 'Removed duplicate dots in ' + fixed + ' numeric cell' + (fixed === 1 ? '' : 's') + '.',
      error: false,
    });
  }

  // ---------- preview ----------
  const combinedWarnings = combinedTabs.flatMap((tab) => {
    const customers = tab.customers.filter((n) => selected.has(n) && groups.has(n));
    if (tab.customers.length && customers.length === 1) {
      return [
        'Combined tab "' +
          combinedTabName(tab, customers) +
          '" needs at least 2 selected customers, so it will be skipped.',
      ];
    }
    return [];
  });
  const warningsA = headers.length
    ? [columnWarnings(colsA, totA, formulaA).join(' '), ...combinedWarnings].filter(Boolean).join(' ')
    : '';
  const warningsB = headers.length ? columnWarnings(colsB, totB, formulaB).join(' ') : '';
  const formulaPreviewA = amountFormulaPreview(colsA, formulaA, topA);
  const formulaPreviewB = amountFormulaPreview(colsB, formulaB, topB);
  const serialAuto = serialSrcB < 0;

  const preview = useMemo(() => {
    if (!selectedNames.length) {
      return { empty: 'Upload a file and select customers to see the preview.' };
    }
    const one = previewFile === 1;
    const top = one ? topA : topB;
    let rows;
    let columns;
    let customerName;
    if (!one) {
      rows = file2Rows();
      columns = colsB;
      customerName = '';
    } else if (previewCustomer === '*') {
      rows = allRows();
      columns = firstTabColumns(colsA);
      customerName = '';
    } else if (previewCustomer.startsWith('combine:')) {
      const combined = combinedAssignments.find((a) => a.tab.id === previewCustomer.slice(8));
      if (!combined) return { empty: 'Select a tab to preview.' };
      rows = combined.customers.flatMap((n) => groups.get(n) || []).map((i) => dataRows[i]);
      columns = colsA;
      customerName = combined.name;
    } else {
      rows = (groups.get(previewCustomer) || []).map((i) => dataRows[i]);
      columns = colsA;
      customerName = previewCustomer;
    }
    const m = buildModel(columns, rows, top, customerName, one ? totA : totB, one ? formulaA : formulaB);
    if (!m.cols.length) return { empty: 'No columns ticked.' };
    return { model: m, rowCount: rows.length };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    selectedNames,
    previewFile,
    previewCustomer,
    colsA,
    colsB,
    topA,
    topB,
    totA,
    totB,
    formulaA,
    formulaB,
    groups,
    dataRows,
    sort,
    combinedAssignments,
    groupSerial,
  ]);

  // ---------- downloads ----------
  async function buildFile(which) {
    const wb = new ExcelJS.Workbook();
    if (which === 1) {
      const used = new Set();
      const tabOpts = { tabColor: file1TabColor, autoFit: autoFitA, columnWidth: colWidthA };
      const firstTabOpts = { tabColor: firstTabColor, autoFit: autoFitA, columnWidth: colWidthA };
      if (firstOn)
        fillSheet(
          wb.addWorksheet(makeSheetName(firstName || 'All customers', used)),
          buildModel(firstTabColumns(colsA), allRows(), topA, '', totA, formulaA),
          firstTabOpts,
        );
      combinedAssignments.forEach(({ customers, name }) => {
        const rows = customers.flatMap((n) => groups.get(n) || []).map((i) => dataRows[i]);
        fillSheet(
          wb.addWorksheet(makeSheetName(name, used)),
          buildModel(colsA, rows, topA, name, totA, formulaA),
          tabOpts,
        );
      });
      const inCombined = new Set(combinedAssignments.flatMap((a) => a.customers));
      selectedNames.forEach((n) => {
        if (inCombined.has(n)) return;
        fillSheet(
          wb.addWorksheet(makeSheetName(n, used)),
          buildModel(colsA, customerRows(n), topA, n, totA, formulaA),
          tabOpts,
        );
      });
    } else {
      fillSheet(
        wb.addWorksheet('All Customers'),
        buildModel(colsB, file2Rows(), topB, '', totB, formulaB),
        {
          mergeSerial,
          autoFit: autoFitB,
          columnWidth: colWidthB,
        },
      );
    }
    saveFile(
      fileBase + (which === 1 ? ' - customer tabs' : ' - all customers') + '.xlsx',
      await wb.xlsx.writeBuffer(),
    );
  }

  async function download(list) {
    if (busy) return;
    if (list.some((w) => !(w === 1 ? colsA : colsB).some((c) => c.on))) {
      setMsg({ text: 'Tick at least one column for each file you download.', error: true });
      return;
    }
    setBusy(true);
    setMsg({ text: 'Creating file…', error: false });
    try {
      for (let i = 0; i < list.length; i++) {
        if (i) await new Promise((r) => setTimeout(r, 600));
        await buildFile(list[i]);
      }
      setMsg({
        text:
          list.length > 1
            ? 'Done. Both files were downloaded. If only one appeared, allow multiple downloads for this site.'
            : 'Done.',
        error: false,
      });
    } catch (e) {
      console.error(e);
      setMsg({ text: 'Could not create the file: ' + ((e && e.message) || e), error: true });
    } finally {
      setBusy(false);
    }
  }

  const tot = previewFile === 1 ? totA : totB;
  const patchTot = (patch) =>
    previewFile === 1 ? setTotA((t) => ({ ...t, ...patch })) : setTotB((t) => ({ ...t, ...patch }));
  const [collapsed, setCollapsed] = useState({});
  const toggleSection = (key) => setCollapsed((c) => ({ ...c, [key]: !c[key] }));

  return (
    <main>
      <h1>Customer Excel Splitter</h1>

      <SavedWork
        items={savedItems}
        saveMsg={saveMsg}
        canSave={!!fileBuffer}
        onSave={saveCopy}
        onLoad={loadCopy}
        onDelete={deleteCopy}
        onClear={clearCurrent}
        collapsed={!!collapsed.saved}
        onToggle={() => toggleSection('saved')}
      />

      <section className="card" aria-labelledby="h-up">
        <SectionHeader
          id="h-up"
          title="1. Upload file (.xlsx / .xls)"
          open={!collapsed.up}
          controls="sec-up"
          onToggle={() => toggleSection('up')}
        />
        <div id="sec-up" hidden={!!collapsed.up}>
        <label className="sr" htmlFor="file">
          Excel file
        </label>
        <input
          type="file"
          id="file"
          accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
          onChange={handleFileChange}
        />
        <div className="row">
          <label>
            Sheet
            <select id="sheet" value={sheetName} onChange={handleSheetChange}>
              {workbook
                ? workbook.SheetNames.map((n) => (
                    <option value={n} key={n}>
                      {n}
                    </option>
                  ))
                : null}
            </select>
          </label>
          <label>
            Header row number
            <input
              type="number"
              id="hrow"
              value={headerRow}
              min="1"
              inputMode="numeric"
              onChange={handleHeaderRowChange}
            />
          </label>
        </div>
        <div className={'mut' + (info.error ? ' err' : '')} id="info" role="status" aria-live="polite">
          {info.text}
        </div>
        </div>
      </section>

      <section className="card" aria-labelledby="h-cust">
        <SectionHeader
          id="h-cust"
          title="2. Customers"
          open={!collapsed.cust}
          controls="sec-cust"
          onToggle={() => toggleSection('cust')}
        />
        <div id="sec-cust" hidden={!!collapsed.cust}>
        <div className="row">
          <label>
            Customer column in your file
            <select id="ccol" value={headers.length ? customerCol : ''} onChange={handleCustomerColumnChange}>
              {headers.map((h, i) => (
                <option value={i} key={i}>
                  {h}
                </option>
              ))}
            </select>
          </label>
        </div>
        <Customers
          groups={groups}
          selected={selected}
          onToggle={toggleCustomer}
          onSelectAll={() => setSelected(new Set(groups.keys()))}
          onSelectNone={() => setSelected(new Set())}
        />
        </div>
      </section>

      <section className="card" aria-labelledby="h-a">
        <SectionHeader
          id="h-a"
          title="3. File 1 columns and tabs"
          open={!collapsed.a}
          controls="sec-a"
          onToggle={() => toggleSection('a')}
        />
        <div id="sec-a" hidden={!!collapsed.a}>
        <p className="mut">
          Tick to include, rename the header, pick the source column, reorder with arrows. The box marked Σ
          means: add this column to the TOTAL row.
        </p>
        <div className="row">
          <label className="inline">
            <input type="checkbox" id="firstOn" checked={firstOn} onChange={(e) => setFirstOn(e.target.checked)} />{' '}
            First tab with all customers, tab name:
          </label>
          <input
            type="text"
            id="firstName"
            value={firstName}
            aria-label="First tab name"
            maxLength={31}
            onChange={(e) => setFirstName(e.target.value)}
          />
        </div>
        <div className="row">
          <label className="inline">
            <input
              type="color"
              id="firstTabColor"
              aria-label="Tab color for the first tab with all customers"
              value={firstTabColor || DEFAULT_FIRST_TAB_COLOR}
              onChange={(e) => setFirstTabColor(e.target.value)}
            />{' '}
            First tab (all customers) color
          </label>
          {firstTabColor ? (
            <button type="button" onClick={() => setFirstTabColor('')}>
              No color on first tab
            </button>
          ) : (
            <button type="button" onClick={() => setFirstTabColor(DEFAULT_FIRST_TAB_COLOR)}>
              Red default
            </button>
          )}
          {firstTabColor && firstTabColor.toLowerCase() !== DEFAULT_FIRST_TAB_COLOR ? (
            <button type="button" onClick={() => setFirstTabColor(DEFAULT_FIRST_TAB_COLOR)}>
              Reset to red
            </button>
          ) : null}
        </div>
        <div className="mut">
          The first tab with all customers (“{firstName || 'All customers'}”) is red by default. Pick any color, or
          remove its tab color.
        </div>
        <div className="row">
          <label className="inline">
            <input
              type="color"
              id="tabColor"
              aria-label="Tab color for other File 1 tabs"
              value={file1TabColor || '#ffd966'}
              onChange={(e) => setFile1TabColor(e.target.value)}
            />{' '}
            Tab color for other File 1 tabs
          </label>
          {file1TabColor ? (
            <button type="button" onClick={() => setFile1TabColor('')}>
              No tab color
            </button>
          ) : null}
        </div>
        <div className="mut">
          Sets the color of the other worksheet tabs (combined and per-customer tabs) in File 1. Leave it unset for
          the default color.
        </div>
        <div className="mut">Tabs preview:</div>
        <TabStrip
          tabs={file1Tabs}
          color={file1TabColor}
          active={previewCustomer}
          onPick={setPreviewCustomer}
        />
        <h3 className="subhead">Combined customer tabs</h3>
        <p className="mut">
          Put two or more customers on one tab. Customers combined here no longer get their own separate tabs.
        </p>
        <CombinedTabs
          tabs={combinedTabs}
          customers={selectedNames}
          onChange={setCombinedTabs}
          onAdd={addCombinedTab}
        />
        <ColumnEditor
          columns={colsA}
          headers={headers}
          onChange={setColsA}
          label="File 1 columns"
          formula={formulaA}
          onFormulaChange={setFormulaA}
          formulaPreview={formulaPreviewA}
        />
        <div className="row">
          <label className="inline">
            <input
              type="checkbox"
              id="autoFitA"
              checked={autoFitA}
              onChange={(e) => setAutoFitA(e.target.checked)}
            />{' '}
            Auto-fit column widths to content (like Ctrl+A → Alt → H → O → W)
          </label>
          {!autoFitA && (
            <label>
              Fixed column width
              <input
                type="number"
                id="colWidthA"
                min="1"
                max="255"
                step="0.5"
                value={colWidthA}
                onChange={(e) => setColWidthA(e.target.value)}
              />
            </label>
          )}
        </div>
        <div className="mut">
          Auto-fit sizes each Excel column to its content (recommended). Untick it to set every column to one fixed
          width — Excel’s default is about 10.
        </div>
        <div className="warn" id="wA" role="status" aria-live="polite">
          {warningsA}
        </div>
        </div>
      </section>

      <section className="card" aria-labelledby="h-b">
        <SectionHeader
          id="h-b"
          title="4. File 2 columns (all customers in one sheet)"
          open={!collapsed.b}
          controls="sec-b"
          onToggle={() => toggleSection('b')}
        />
        <div id="sec-b" hidden={!!collapsed.b}>
        <ColumnEditor
          columns={colsB}
          headers={headers}
          onChange={setColsB}
          label="File 2 columns"
          formula={formulaB}
          onFormulaChange={setFormulaB}
          formulaPreview={formulaPreviewB}
        />
        <label className="inline row">
          <input
            type="checkbox"
            id="mergeSerial"
            checked={mergeSerial}
            onChange={(e) => setMergeSerial(e.target.checked)}
          />{' '}
          Merge only S.L NO. cells in File 2 (same serial shows once)
        </label>
        {mergeSerial && (
          <div className="mut">
            No rows are combined. Only the S.L NO. cell is merged — every product, customer and other row stays on
            its own line, and no other column is ever merged.
            {serialAuto
              ? ' To merge serial numbers, set the source of the S.L NO. row above to the serial column in your uploaded file, instead of “Auto serial 1,2,3…”.'
              : ''}
          </div>
        )}
        <label className="inline row">
          <input
            type="checkbox"
            id="groupSerial"
            checked={groupSerial}
            onChange={(e) => setGroupSerial(e.target.checked)}
          />{' '}
          Group File 2 rows by S.L NO. (same serial together; rows stay separate)
        </label>
        {groupSerial && serialAuto && (
          <div className="mut">
            S.L NO. is using automatic numbering, which never repeats, so there is nothing to group. Set the source
            of the S.L NO. row above to the serial column in your uploaded file.
          </div>
        )}
        {groupSerial && (
          <div className="mut">
            This only changes the row order so the S.L NO. cells can merge — it never joins rows or merges other
            cells. Leave it unticked to keep the original row order.
          </div>
        )}
        <div className="warn" id="wB" role="status" aria-live="polite">
          {warningsB}
        </div>
        <div className="row">
          <label className="inline">
            <input
              type="checkbox"
              id="autoFitB"
              checked={autoFitB}
              onChange={(e) => setAutoFitB(e.target.checked)}
            />{' '}
            Auto-fit column widths to content (like Ctrl+A → Alt → H → O → W)
          </label>
          {!autoFitB && (
            <label>
              Fixed column width
              <input
                type="number"
                id="colWidthB"
                min="1"
                max="255"
                step="0.5"
                value={colWidthB}
                onChange={(e) => setColWidthB(e.target.value)}
              />
            </label>
          )}
        </div>
        <div className="mut">
          Auto-fit sizes each Excel column to its content (recommended). Untick it to set every column to one fixed
          width — Excel’s default is about 10.
        </div>
        <label className="inline row">
          <input type="checkbox" id="sort" checked={sort} onChange={(e) => setSort(e.target.checked)} /> Group
          rows by customer
        </label>
        </div>
      </section>

      <section className="card" aria-labelledby="h-pv">
        <SectionHeader
          id="h-pv"
          title="5. Preview and edit top text"
          open={!collapsed.pv}
          controls="sec-pv"
          onToggle={() => toggleSection('pv')}
        />
        <div id="sec-pv" hidden={!!collapsed.pv}>
        <div className="row">
          <button
            id="v1"
            type="button"
            aria-pressed={previewFile === 1}
            onClick={() => setPreviewFile(1)}
          >
            File 1 (customer tab)
          </button>
          <button
            id="v2"
            type="button"
            aria-pressed={previewFile === 2}
            onClick={() => setPreviewFile(2)}
          >
            File 2 (all customers)
          </button>
          <input
            type="text"
            id="psearch"
            aria-label="Search customers to preview"
            placeholder="Search customer or tab"
            hidden={previewFile !== 1}
            value={previewSearch}
            onChange={handlePreviewSearch}
          />
          <select
            id="pcust"
            aria-label="Tab to preview"
            hidden={previewFile !== 1}
            value={previewCustomer}
            onChange={(e) => setPreviewCustomer(e.target.value)}
          >
            {previewOptions.map((o) => (
              <option value={o.value} key={o.value}>
                {o.label}
              </option>
            ))}
          </select>
        </div>
        {previewFile === 1 && previewSearch.trim() && !matchedPreviewOptions.length && (
          <div className="mut">No customers match “{previewSearch.trim()}”.</div>
        )}
        {dotIssueCount > 0 && (
          <div className="warn dot-warn" role="status" aria-live="polite">
            <span>
              {dotIssueCount} numeric cell{dotIssueCount === 1 ? '' : 's'} contain double dots (..), like 0..14.
              They are highlighted below and ignored in totals until fixed.
            </span>
            <button type="button" id="fixDots" onClick={handleFixDoubleDots}>
              Remove duplicate dots (.. → .)
            </button>
          </div>
        )}
        <p className="mut">
          Type directly in the top rows. Use Center for a title, or Left and Right for two sides. You can use all
          three on one line. {'{customer}'} becomes the customer name.
        </p>
        <div className="sheet">
          <div id="pvtop">
            <TopLinesEditor
              lines={previewFile === 1 ? topA : topB}
              onChange={previewFile === 1 ? setTopA : setTopB}
            />
          </div>
          <div id="pvtab">
            <Preview
              empty={preview.empty}
              model={preview.model}
              rowCount={preview.rowCount}
              mergeSerial={previewFile === 2 && mergeSerial}
            />
          </div>
          {previewFile === 1 && (
            <TabStrip
              tabs={file1Tabs}
              color={file1TabColor}
              active={previewCustomer}
              onPick={setPreviewCustomer}
            />
          )}
        </div>
        <div className="row">
          <label className="inline">
            <input type="checkbox" id="totOn" checked={tot.on} onChange={(e) => patchTot({ on: e.target.checked })} />{' '}
            Show total row, label:
          </label>
          <input
            type="text"
            id="totLb"
            value={tot.label}
            aria-label="Total row label"
            onChange={(e) => patchTot({ label: e.target.value })}
          />
        </div>
        </div>
      </section>

      <section className="card" aria-labelledby="h-dl">
        <SectionHeader
          id="h-dl"
          title="6. Download"
          open={!collapsed.dl}
          controls="sec-dl"
          onToggle={() => toggleSection('dl')}
        />
        <div id="sec-dl" hidden={!!collapsed.dl}>
        <div className="row">
          <button className="p" id="d1" type="button" disabled={busy || !selectedNames.length} onClick={() => download([1])}>
            Download File 1 (customer tabs)
          </button>
          <button className="p" id="d2" type="button" disabled={busy || !selectedNames.length} onClick={() => download([2])}>
            Download File 2 (all customers)
          </button>
          <button id="d3" type="button" disabled={busy || !selectedNames.length} onClick={() => download([1, 2])}>
            Download both
          </button>
        </div>
        <div id="msg" className={'mut' + (msg.error ? ' err' : '')} role="status" aria-live="polite">
          {msg.text}
        </div>
        </div>
      </section>
    </main>
  );
}
