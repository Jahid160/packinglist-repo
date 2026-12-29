import { DECIMAL_KEYS, LINE_STYLES, NUMERIC_KEYS } from './constants.js';

// ---------- numbers ----------
// Returns a number for numeric values or number-like text ("1,200", " 12 "), otherwise null.
export function toNumber(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (typeof v === 'string') {
    const t = v.replace(/,/g, '').trim();
    if (t !== '' && isFinite(t)) return +t;
  }
  return null;
}
export const num = (v) => toNumber(v) ?? 0;

// Numeric cells sometimes arrive as text like "0..14" (two dots). Detect and normalize them.
export const hasDoubleDot = (v) => typeof v === 'string' && /\.\./.test(v);
export const normalizeDoubleDots = (v) =>
  typeof v === 'string' ? v.replace(/\.{2,}/g, '.') : v;

// ---------- customers ----------
export function groupRows(dataRows, customerIndex) {
  const groups = new Map();
  dataRows.forEach((r, i) => {
    const n = String(r[customerIndex] ?? '').trim() || 'Unknown';
    if (!groups.has(n)) groups.set(n, []);
    groups.get(n).push(i);
  });
  return groups;
}

// The first tab (all customers) uses the plural header, matching the original paper layout.
export const firstTabColumns = (a) =>
  a.map((c) => (c.key === 'customer' && c.label === 'Customer Name' ? { ...c, label: 'Customers Name' } : c));

// ---------- model shared by preview and Excel ----------
// Where the TOTAL label goes: the columns before the first summed one, or the first unsummed column.
export function totalLayout(sums) {
  const n = sums.length;
  const first = sums.findIndex((s) => s !== null);
  if (first === -1) return { start: 0, end: n - 1 };
  if (first > 0) return { start: 0, end: first - 1 };
  const free = sums.findIndex((s) => s === null);
  return free === -1 ? null : { start: free, end: free };
}

export function buildModel(columns, rows, top, customer, total, formula) {
  const cols = columns.filter((c) => c.on);
  const f = formula && formula.a && formula.b ? formula : { a: 'qty', b: 'rate' };
  const qi = cols.findIndex((c) => c.key === f.a);
  const ri = cols.findIndex((c) => c.key === f.b);
  const body = rows.map((row, i) =>
    cols.map((c) => {
      if (c.src === '#serial') return { v: i + 1 };
      if (c.src[0] === 'c') {
        let v = row[+c.src.slice(1)];
        if (v === '' || v == null) return { v: null };
        if (NUMERIC_KEYS.includes(c.key)) {
          const n = toNumber(v);
          if (n !== null) v = n;
          else if (hasDoubleDot(v)) return { v, warnDoubleDot: true };
        }
        return { v };
      }
      return { v: null };
    }),
  );
  if (qi >= 0 && ri >= 0)
    cols.forEach((c, j) => {
      if (c.src === '#formula')
        body.forEach((r) => {
          r[j] = { v: num(r[qi].v) * num(r[ri].v), formula: true };
        });
    });
  const sums = cols.map((c, j) => (c.sum ? body.reduce((s, r) => s + num(r[j].v), 0) : null));
  const rep = (s) => String(s || '').replace(/\{customer\}/gi, customer || '');
  const topLines = top
    .map((t) => ({ left: rep(t.left), center: rep(t.center), right: rep(t.right), size: t.size }))
    .filter((t) => t.left || t.center || t.right);
  const firstRow = topLines.length + 2;
  const formulaPreview =
    qi >= 0 && ri >= 0
      ? `=${colLetter(qi + 1)}${firstRow}*${colLetter(ri + 1)}${firstRow}`
      : '';
  return {
    cols,
    body,
    sums,
    qi,
    ri,
    formulaPreview,
    total,
    layout: totalLayout(sums),
    top: topLines,
  };
}

// Shows the Excel formula the Amount column will use for its first data row.
export function amountFormulaPreview(columns, formula, top) {
  const cols = columns.filter((c) => c.on);
  const f = formula && formula.a && formula.b ? formula : { a: 'qty', b: 'rate' };
  const a = cols.findIndex((c) => c.key === f.a);
  const b = cols.findIndex((c) => c.key === f.b);
  if (a < 0 || b < 0) return '';
  const row = (top || []).filter((t) => t && (t.left || t.center || t.right)).length + 2;
  return `=${colLetter(a + 1)}${row}*${colLetter(b + 1)}${row}`;
}

export const fmt = (c, v) =>
  v == null
    ? ''
    : v instanceof Date
      ? v.toLocaleDateString()
      : DECIMAL_KEYS.includes(c.key) && typeof v === 'number'
        ? v.toFixed(2)
        : String(v);

// Consecutive rows that share the same non-empty value in column j.
// Used to merge repeated S.L NO. cells so the serial number prints only once.
export function mergeRuns(body, j) {
  const runs = [];
  let i = 0;
  while (i < body.length) {
    const v = body[i][j] && body[i][j].v;
    const key = v == null ? '' : String(v).trim();
    let k = i + 1;
    if (key) {
      while (k < body.length) {
        const w = body[k][j] && body[k][j].v;
        if (w == null || String(w).trim() !== key) break;
        k++;
      }
    }
    if (k - i > 1) runs.push({ start: i, end: k - 1 });
    i = k;
  }
  return runs;
}

// Reorders rows so that rows sharing the same value in source column `index`
// sit next to each other, keeping the first-appearance order of the groups.
// Blank values stay as individual rows in their original place.
export function orderBySerial(rows, index) {
  if (index < 0) return rows;
  const order = [];
  const byKey = new Map();
  for (const row of rows) {
    const v = row[index];
    const key = v == null ? '' : String(v).trim();
    if (!key) {
      order.push([row]);
      continue;
    }
    let group = byKey.get(key);
    if (!group) {
      group = [];
      byKey.set(key, group);
      order.push(group);
    }
    group.push(row);
  }
  return order.flat();
}

export function columnWarnings(cols, total, formula) {
  const on = cols.filter((c) => c.on);
  const w = [];
  if (!on.length) return ['No columns are ticked, so the sheet will be empty.'];
  const has = (k) => on.some((c) => c.key === k);
  const formulaOn = on.some((c) => c.src === '#formula');
  const f = formula && formula.a && formula.b ? formula : { a: 'qty', b: 'rate' };
  const labelFor = (k) => {
    const c = cols.find((x) => x.key === k);
    return c ? c.label || c.key : k;
  };
  if (formulaOn && (!has(f.a) || !has(f.b)))
    w.push(
      'Amount uses ' +
        labelFor(f.a) +
        ' × ' +
        labelFor(f.b) +
        ', but the ' +
        (!has(f.a) ? labelFor(f.a) : labelFor(f.b)) +
        ' column is not ticked, so Amount stays empty.',
    );
  if (formulaOn) {
    const blank = [f.a, f.b].filter((k) => {
      const c = on.find((x) => x.key === k);
      return c && c.src === '';
    });
    if (blank.length)
      w.push(
        'Amount uses ' +
          labelFor(f.a) +
          ' × ' +
          labelFor(f.b) +
          ', but the ' +
          blank.map(labelFor).join(' and ') +
          ' source column is not mapped, so Amount will be 0. Pick a source column for it.',
      );
  }
  const blankSums = on.filter(
    (c) => c.sum && c.src === '' && !(formulaOn && (c.key === 'qty' || c.key === 'rate')),
  );
  if (blankSums.length)
    w.push(
      'These columns are added to the total but have no source column, so they will count as 0: ' +
        blankSums.map((c) => c.label || c.key).join(', ') +
        '.',
    );
  const sums = on.map((c) => (c.sum ? 0 : null));
  if (total.on && !totalLayout(sums))
    w.push(
      'Every column is added to the total, so there is no space for the "' +
        total.label +
        '" label. Untick Σ on one column.',
    );
  return w;
}

// ---------- Excel writer ----------
export function colLetter(n) {
  let s = '';
  while (n) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function sheetName(n, used) {
  const b =
    String(n)
      .replace(/[\\\/\?\*\[\]:]/g, ' ')
      .trim()
      .replace(/^'+|'+$/g, '')
      .slice(0, 31) || 'Unknown';
  let s = b;
  let k = 2;
  while (used.has(s.toLowerCase())) {
    const x = ' (' + k + ')';
    s = b.slice(0, 31 - x.length) + x;
    k++;
  }
  used.add(s.toLowerCase());
  return s;
}

// Display width: Chinese/Japanese/Korean and other wide characters take two columns.
export const textWidth = (s) => {
  let w = 0;
  for (const ch of String(s))
    w += ch.codePointAt(0) >= 0x1100 && /[\u1100-\u115f\u2e80-\u4dbf\u4e00-\u9fff\uf900-\ufaff\ufe30-\ufe4f\uff00-\uff60\uffe0-\uffe6]/.test(ch) ? 2 : 1;
  return w;
};

function writeTopLine(ws, r, line, n, font) {
  const put = (a, b, val, horizontal) => {
    if (b > a) ws.mergeCells(r, a, r, b);
    const c = ws.getCell(r, a);
    c.value = val;
    c.alignment = { horizontal, vertical: 'middle' };
    c.font = font;
  };
  const { left, center, right } = line;
  if (n < 2 || (center && n < 3)) return put(1, n, [left, center, right].filter(Boolean).join('   '), 'center');
  if (center) {
    if (!left && !right) return put(1, n, center, 'center');
    const side = Math.max(1, Math.floor(n / 4));
    if (left) put(1, side, left, 'left');
    put(side + 1, n - side, center, 'center');
    if (right) put(n - side + 1, n, right, 'right');
    return;
  }
  const half = Math.max(1, Math.floor(n / 2));
  if (left) put(1, half, left, 'left');
  if (right) put(half + 1, n, right, 'right');
}

// Number of lines `text` takes when word-wrapped at `width` character units.
function lineCount(text, width) {
  const words = String(text).split(/\s+/).filter(Boolean);
  if (!words.length) return 1;
  const w0 = Math.max(1, width);
  let lines = 1;
  let cur = 0;
  for (const word of words) {
    const ww = textWidth(word);
    if (ww > w0) {
      if (cur > 0) {
        lines++;
        cur = 0;
      }
      lines += Math.floor((ww - 1) / w0);
      cur = ww % w0 || w0;
      continue;
    }
    if (cur === 0) cur = ww;
    else if (cur + 1 + ww <= w0) cur += 1 + ww;
    else {
      lines++;
      cur = ww;
    }
  }
  return lines;
}

// Narrowest width that lets a header label wrap into at most `maxLines` lines.
// Headers have wrapText on, so long labels such as "Quantity (Pcs.)" can use two lines.
function headerWidth(label, maxLines = 2) {
  const s = String(label || '').trim();
  if (!s) return 0;
  const total = textWidth(s);
  const words = s.split(/\s+/);
  let w = Math.max(1, ...words.map(textWidth));
  while (w < total && lineCount(s, w) > maxLines) w++;
  return Math.min(w, total);
}

// A4 paper size (Excel paperSize 9) in pixels at 96 dpi, minus the side margins below.
const A4_SHORT_PX = Math.floor((210 / 25.4) * 96);
const A4_LONG_PX = Math.floor((297 / 25.4) * 96);
const PAGE_MARGIN_SIDE = 0.3; // inches
const PRINTABLE_PORTRAIT_PX = Math.floor(A4_SHORT_PX - PAGE_MARGIN_SIDE * 2 * 96);
const PRINTABLE_LANDSCAPE_PX = Math.floor(A4_LONG_PX - PAGE_MARGIN_SIDE * 2 * 96);
const MIN_COL_WIDTH = 3; // keeps an empty spacer column tiny
const COL_PADDING = 2;

export function fillSheet(ws, m, opts) {
  const cols = m.cols;
  const n = cols.length;
  if (!n) return;
  if (opts && opts.tabColor) {
    // Tab color of the worksheet (right-click the sheet tab in Excel → Tab Color).
    const hex = String(opts.tabColor).replace(/^#/, '').trim();
    if (/^[0-9a-f]{6}$/i.test(hex)) ws.properties.tabColor = { argb: 'FF' + hex.toUpperCase() };
  }
  const bd = { style: 'thin' };
  const BORDER = { top: bd, left: bd, bottom: bd, right: bd };
  const YELLOW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  const CENTER = { horizontal: 'center', vertical: 'middle', wrapText: true };
  const CENTER_NOWRAP = { horizontal: 'center', vertical: 'middle', wrapText: false };
  let r = 1;
  m.top.forEach((t) => {
    const st = LINE_STYLES[t.size] || LINE_STYLES.normal;
    writeTopLine(ws, r, t, n, { size: st.sz, bold: !!st.b, italic: !!st.i });
    ws.getRow(r).height = st.h;
    r++;
  });
  const headerRow = r;
  cols.forEach((c, j) => {
    const x = ws.getCell(r, j + 1);
    x.value = c.label;
    x.font = { bold: true };
    x.fill = YELLOW;
    x.border = BORDER;
    x.alignment = CENTER;
  });
  ws.getRow(r).height = 32;
  r++;
  const first = r;
  m.body.forEach((row) => {
    cols.forEach((c, j) => {
      const x = ws.getCell(r, j + 1);
      const d = row[j];
      x.border = BORDER;
      x.alignment = CENTER_NOWRAP;
      if (DECIMAL_KEYS.includes(c.key)) x.numFmt = '0.00';
      if (d.formula)
        x.value = { formula: `${colLetter(m.qi + 1)}${r}*${colLetter(m.ri + 1)}${r}`, result: d.v };
      else {
        x.value = d.v;
        if (d.v instanceof Date) x.numFmt = 'dd/mm/yyyy';
      }
    });
    ws.getRow(r).height = 28;
    r++;
  });
  if (opts && opts.mergeSerial) {
    const j = cols.findIndex((c) => c.key === 'serial');
    if (j >= 0)
      mergeRuns(m.body, j).forEach((run) => {
        ws.mergeCells(first + run.start, j + 1, first + run.end, j + 1);
        ws.getCell(first + run.start, j + 1).alignment = { ...CENTER, vertical: 'middle' };
      });
  }
  if (m.total.on) {
    const last = r - 1;
    cols.forEach((c, j) => {
      const x = ws.getCell(r, j + 1);
      x.fill = YELLOW;
      x.border = BORDER;
      x.alignment = CENTER;
      x.font = { bold: true };
    });
    if (m.layout) {
      if (m.layout.end > m.layout.start) ws.mergeCells(r, m.layout.start + 1, r, m.layout.end + 1);
      ws.getCell(r, m.layout.start + 1).value = m.total.label;
    }
    cols.forEach((c, j) => {
      if (m.sums[j] === null) return;
      const x = ws.getCell(r, j + 1);
      if (DECIMAL_KEYS.includes(c.key)) x.numFmt = '0.00';
      x.value =
        last >= first
          ? { formula: `SUM(${colLetter(j + 1)}${first}:${colLetter(j + 1)}${last})`, result: m.sums[j] }
          : 0;
    });
    ws.getRow(r).height = 26;
  }
  // Every column can either auto-fit its content (like Excel AutoFit Column Width)
  // or use one fixed width chosen in the app.
  let fixedWidth = null;
  if (opts && opts.autoFit === false) {
    const nWidth = Number(opts.columnWidth);
    fixedWidth = Math.min(255, Math.max(1, isFinite(nWidth) && nWidth > 0 ? nWidth : 10));
  }
  const widths = cols.map((c, j) => {
    if (fixedWidth !== null) return fixedWidth;
    let w = headerWidth(c.label, 2);
    m.body.forEach((row) => {
      const v = row[j].v;
      w = Math.max(w, v instanceof Date ? 10 : textWidth(fmt(c, v)));
    });
    if (m.total.on && m.sums[j] !== null && m.sums[j] !== undefined) {
      w = Math.max(w, textWidth(fmt(c, m.sums[j])));
    }
    return Math.max(MIN_COL_WIDTH, Math.ceil(w) + COL_PADDING);
  });
  // Make sure the TOTAL label fits inside its merged cells when auto-fitting.
  if (fixedWidth === null && m.total.on && m.layout) {
    const need = textWidth(m.total.label) + COL_PADDING;
    let have = 0;
    for (let j = m.layout.start; j <= m.layout.end; j++) have += widths[j];
    if (have < need) widths[m.layout.end] += need - have;
  }
  widths.forEach((w, j) => {
    ws.getColumn(j + 1).width = w;
  });

  // Excel column width unit ≈ 7 px per character plus 5 px padding.
  const totalPx = widths.reduce((sum, w) => sum + w * 7 + 5, 0);
  const lastRow = m.total.on ? r : r - 1;
  Object.assign(ws.pageSetup, {
    paperSize: 9, // A4
    orientation: totalPx <= PRINTABLE_PORTRAIT_PX ? 'portrait' : 'landscape',
    fitToPage: true,
    fitToWidth: 1, // one page wide; never split columns onto another page
    fitToHeight: 0, // as many pages tall as needed
    scale: undefined,
    horizontalCentered: true,
    verticalCentered: false,
    margins: { left: PAGE_MARGIN_SIDE, right: PAGE_MARGIN_SIDE, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
    printArea: `A1:${colLetter(n)}${lastRow}`,
    printTitlesRow: `${headerRow}:${headerRow}`,
  });
  ws.views = [{ state: 'frozen', ySplit: headerRow }];
}

export function saveFile(filename, data) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(
    new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
  );
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}
