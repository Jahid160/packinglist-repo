'use strict';
/* Customer Excel Splitter — reads a packing list, groups rows by customer and writes styled Excel files.
   Everything runs in the browser; nothing is uploaded. */

const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

// ---------- constants ----------
const STORAGE_KEY = 'xsplit3';
const DEFAULT_FIRST_TAB = 'CRTN & ACCS LIST';
const PREVIEW_LIMIT = 60;
const NUMERIC_KEYS = ['qty', 'rate', 'weight', 'amount']; // stored as real numbers so Excel formulas work
const DECIMAL_KEYS = ['weight', 'amount'];                // shown with two decimals
const SUM_BY_DEFAULT = ['qty', 'weight', 'amount'];

const FILE1_COLUMNS = [['serial', 'S.L NO.'], ['blank', ''], ['crtn', 'Crtn No.'], ['supplier', 'Supplier Name'], ['customer', 'Customer Name'], ['product', 'Products Name'], ['qty', 'Quantity (Pcs.)'], ['weight', 'New Weight'], ['rate', 'Rate (Tk.)'], ['amount', 'Amount (TK.)']];
const FILE2_COLUMNS = [['serial', 'S.L NO.'], ['blank', ''], ['crtn', 'Crtn No.'], ['supplier', 'Supplier Name'], ['customer', 'Customers Name'], ['mobile', 'Customer Mobile'], ['attrs', 'Customer Attrs'], ['product', 'Products Name'], ['qty', 'Quantity (Pcs.)'], ['weight', 'New Weight'], ['rate', 'Rate (Tk.)'], ['amount', 'Amount (TK.)']];
// Header text in the source file that identifies each column automatically.
const HEADER_PATTERNS = { crtn: /箱号/, supplier: /sender/i, customer: /receiver/i, mobile: /units|电话/i, product: /descri/i, qty: /quantit/i, weight: /weight/i };

const LINE_STYLES = { big: { sz: 26, b: 1, i: 0, h: 40 }, title: { sz: 20, b: 0, i: 1, h: 30 }, sub: { sz: 13, b: 1, i: 1, h: 22 }, small: { sz: 11, b: 0, i: 1, h: 20 }, bold: { sz: 12, b: 1, i: 0, h: 22 }, normal: { sz: 12, b: 0, i: 0, h: 20 } };
const LINE_STYLE_OPTIONS = [['big', 'Big bold title'], ['title', 'Title italic'], ['sub', 'Bold italic'], ['small', 'Small italic'], ['bold', 'Bold'], ['normal', 'Normal']];
const defaultTopFile1 = () => [{ left: '', center: 'PACKING LIST', right: '', size: 'big' }, { left: 'Shipment Date:', center: '', right: 'Shipment/Ctns.', size: 'bold' }];
const defaultTopFile2 = () => [{ left: '', center: 'Green Telecom & Air Cargo', right: '', size: 'title' }, { left: '', center: 'All kinds of mobile accessories & hardware repairing', right: '', size: 'sub' }, { left: '', center: 'Device data cable whole seller & retailer', right: '', size: 'sub' }, { left: '', center: 'Shop # 32: B.B Square Patal Sharak Market Gulistan, Dhaka-1000', right: '', size: 'small' }, { left: 'Shipment Date:', center: '', right: 'Shipment/Ctns.', size: 'bold' }, { left: '', center: 'Cartons & Accessories list', right: '', size: 'sub' }];
const defaultTotal1 = () => ({ on: true, label: 'TOTAL' });
const defaultTotal2 = () => ({ on: false, label: 'TOTAL' });

// ---------- state ----------
let workbook = null, fileBuffer = null, pendingRestore = null, autosaveTimer = null, fileBase = 'file';
let headers = [], dataRows = [], colsA = [], colsB = [];
let groups = new Map(), selected = new Set(), settings = {}, previewFile = 1, previewCustomer = '', busy = false;
try { settings = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}') } catch (e) { settings = {} }
const TOP = { A: settings.topA || defaultTopFile1(), B: settings.topB || defaultTopFile2() };
const TOT = { A: settings.totA || defaultTotal1(), B: settings.totB || defaultTotal2() };
if (settings.sort === false) $('#sort').checked = false;
if (settings.firstOn === false) $('#firstOn').checked = false;
if (settings.firstName) $('#firstName').value = settings.firstName;

const libsReady = typeof XLSX !== 'undefined' && typeof ExcelJS !== 'undefined';
if (!libsReady) {
  $('#info').innerHTML = '<span class="err">The Excel tools failed to load. Check your connection and reload the page.</span>';
  $('#file').disabled = true;
}

const setInfo = (t, isErr) => { $('#info').className = isErr ? 'mut err' : 'mut'; $('#info').textContent = t };
const setMsg = (t, isErr) => { $('#msg').className = isErr ? 'mut err' : 'mut'; $('#msg').textContent = t };
const setSaveMsg = t => { $('#svmsg').textContent = t };

// ---------- numbers ----------
// Returns a number for numeric values or number-like text ("1,200", " 12 "), otherwise null.
function toNumber(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (typeof v === 'string') { const t = v.replace(/,/g, '').trim(); if (t !== '' && isFinite(t)) return +t }
  return null;
}
const num = v => toNumber(v) ?? 0;

// ---------- column settings ----------
function guessSource(key) {
  if (key === 'serial') return '#serial';
  if (key === 'amount') return '#formula';
  if (HEADER_PATTERNS[key]) { const i = headers.findIndex(h => HEADER_PATTERNS[key].test(h)); return i >= 0 ? 'c' + i : '' }
  return '';
}
// Builds the column list from a template, applying saved labels, sources and order.
function buildColumns(template, savedKey) {
  const saved = settings[savedKey] || [], byKey = new Map(saved.map(x => [x.key, x]));
  const out = template.map(([key, label]) => ({ key, label, on: true, src: guessSource(key), sum: SUM_BY_DEFAULT.includes(key) }));
  out.forEach(c => {
    const x = byKey.get(c.key); if (!x) return;
    c.label = x.label; c.on = x.on; if (x.sum !== undefined) c.sum = x.sum;
    if (x.sn === '' || (x.sn && x.sn[0] === '#')) c.src = x.sn;
    else { const i = headers.indexOf(x.sn); if (i >= 0) c.src = 'c' + i }
  });
  if (saved.length) {
    const order = k => {
      const i = saved.findIndex(x => x.key === k); if (i >= 0) return i;
      for (let q = template.findIndex(t => t[0] === k) - 1; q >= 0; q--) { const j = saved.findIndex(x => x.key === template[q][0]); if (j >= 0) return j + .5 }
      return -1;
    };
    out.sort((a, b) => order(a.key) - order(b.key));
  }
  return out;
}
function saveSettings() {
  const pack = a => a.map(x => ({ key: x.key, label: x.label, on: x.on, sum: x.sum, sn: x.src[0] === 'c' ? headers[+x.src.slice(1)] : x.src }));
  settings = { A: pack(colsA), B: pack(colsB), topA: TOP.A, topB: TOP.B, totA: TOT.A, totB: TOT.B, sort: $('#sort').checked, firstOn: $('#firstOn').checked, firstName: $('#firstName').value };
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(settings)) } catch (e) { }
  scheduleAutosave();
}
const sourceOptions = cur => [['', '— blank —'], ['#serial', 'Auto serial 1,2,3…'], ['#formula', 'Qty × Rate (formula)']].concat(headers.map((h, i) => ['c' + i, h]))
  .map(([v, t]) => `<option value="${v}" ${v === cur ? 'selected' : ''}>${esc(t)}</option>`).join('');
const colName = c => c.label || ('column ' + c.key);

function renderColumns(el, arr) {
  el.innerHTML = '<div class="mr mh" aria-hidden="true"><span>Use</span><span>Header</span><span>Source</span><span>Σ</span><span></span><span></span></div>' +
    arr.map((c, i) => { const n = esc(colName(c)); return `<div class="mr">` +
      `<input type="checkbox" data-i="${i}" data-f="on" aria-label="Include ${n}" ${c.on ? 'checked' : ''}>` +
      `<input type="text" data-i="${i}" data-f="label" aria-label="Header text for ${n}" value="${esc(c.label)}">` +
      `<select data-i="${i}" data-f="src" aria-label="Source column for ${n}">${sourceOptions(c.src)}</select>` +
      `<input type="checkbox" data-i="${i}" data-f="sum" title="Add to total" aria-label="Add ${n} to total" ${c.sum ? 'checked' : ''}>` +
      `<button type="button" data-i="${i}" data-m="-1" aria-label="Move ${n} up" ${i === 0 ? 'disabled' : ''}>↑</button>` +
      `<button type="button" data-i="${i}" data-m="1" aria-label="Move ${n} down" ${i === arr.length - 1 ? 'disabled' : ''}>↓</button></div>` }).join('');
  const apply = t => { const c = arr[+t.dataset.i]; if (!c || !t.dataset.f) return; const f = t.dataset.f; c[f] = (f === 'on' || f === 'sum') ? t.checked : t.value; saveSettings(); refreshOutputs() };
  // Text fields update while typing; checkboxes and selects on change. One handler per event, so each edit runs once.
  el.oninput = e => { if (e.target.type === 'text') apply(e.target) };
  el.onchange = e => { if (e.target.type !== 'text') apply(e.target) };
  el.onclick = e => {
    const b = e.target.closest('button'); if (!b) return;
    const i = +b.dataset.i, m = +b.dataset.m, j = i + m; if (j < 0 || j >= arr.length) return;
    [arr[i], arr[j]] = [arr[j], arr[i]]; renderColumns(el, arr); saveSettings(); refreshOutputs();
    (el.querySelector(`button[data-i="${j}"][data-m="${m}"]:not(:disabled)`) || el.querySelector(`button[data-i="${j}"][data-m="${-m}"]`))?.focus();
  };
}

// ---------- file loading ----------
$('#file').onchange = e => {
  const f = e.target.files[0]; if (!f) return;
  setInfo('Reading ' + f.name + '…');
  f.arrayBuffer().then(buf => new Promise(r => setTimeout(r, 30)).then(() => {
    openBuffer(buf, f.name.replace(/\.[^.]+$/, '')); loadSheet();
  })).catch(() => setInfo('Could not read this file. Make sure it is an .xlsx or .xls Excel file.', true));
};
function openBuffer(buf, name) {
  workbook = XLSX.read(buf, { type: 'array', cellDates: true });
  if (!workbook.SheetNames.length) throw new Error('No sheets');
  fileBuffer = buf; fileBase = name;
  $('#sheet').innerHTML = workbook.SheetNames.map(n => `<option>${esc(n)}</option>`).join('');
}
$('#sheet').onchange = $('#hrow').onchange = () => loadSheet();
function loadSheet() {
  if (!workbook) return;
  if (!workbook.Sheets[$('#sheet').value]) $('#sheet').value = workbook.SheetNames[0];
  const a = XLSX.utils.sheet_to_json(workbook.Sheets[$('#sheet').value], { header: 1, defval: '', raw: true });
  const hr = Math.max(1, +$('#hrow').value || 1) - 1;
  headers = (a[hr] || []).map((v, i) => String(v).replace(/\s+/g, ' ').trim() || 'Column ' + (i + 1));
  dataRows = a.slice(hr + 1).filter(r => r.some(v => v !== '' && v != null));
  $('#ccol').innerHTML = headers.map((h, i) => `<option value="${i}">${esc(h)}</option>`).join('');
  let ci = headers.findIndex(h => HEADER_PATTERNS.customer.test(h));
  if (pendingRestore && pendingRestore.ccol !== undefined && headers.includes(pendingRestore.ccol)) ci = headers.indexOf(pendingRestore.ccol);
  if (ci >= 0) $('#ccol').value = ci;
  colsA = buildColumns(FILE1_COLUMNS, 'A'); colsB = buildColumns(FILE2_COLUMNS, 'B');
  renderColumns($('#tA'), colsA); renderColumns($('#tB'), colsB); groupRows();
  if (!headers.length) setInfo('This sheet looks empty. Try another sheet or header row.', true);
  else setInfo(dataRows.length + ' data rows, ' + headers.length + ' columns found.' + (ci < 0 ? ' Pick the customer column in step 2.' : ''));
}

// ---------- customers ----------
$('#ccol').onchange = groupRows;
function groupRows() {
  groups = new Map(); const ci = +$('#ccol').value || 0;
  dataRows.forEach((r, i) => { const n = String(r[ci] ?? '').trim() || 'Unknown'; if (!groups.has(n)) groups.set(n, []); groups.get(n).push(i) });
  selected = pendingRestore && pendingRestore.sel ? new Set(pendingRestore.sel.filter(n => groups.has(n))) : new Set(groups.keys());
  pendingRestore = null; renderChips();
}
function renderChips() {
  $('#chips').innerHTML = [...groups].map(([n, v]) => `<label class="chip"><input type="checkbox" data-n="${esc(n)}" ${selected.has(n) ? 'checked' : ''}>${esc(n)} <span aria-label="${v.length} rows">${v.length}</span></label>`).join('');
  refreshAll();
}
const selectedNames = () => [...groups.keys()].filter(n => selected.has(n));
function refreshAll() {
  const ns = selectedNames(), firstOn = $('#firstOn').checked;
  ['#d1', '#d2', '#d3'].forEach(s => $(s).disabled = busy || !ns.length);
  $('#svbtn').disabled = !fileBuffer;
  if (!ns.includes(previewCustomer) && !(firstOn && previewCustomer === '*')) previewCustomer = firstOn ? '*' : (ns[0] || '');
  $('#pcust').innerHTML = (firstOn ? `<option value="*" ${previewCustomer === '*' ? 'selected' : ''}>First tab: all customers</option>` : '') +
    ns.map(n => `<option value="${esc(n)}" ${n === previewCustomer ? 'selected' : ''}>${esc(n)}</option>`).join('');
  renderTopLines(); refreshOutputs(); scheduleAutosave();
}
$('#chips').onchange = e => { const n = e.target.dataset.n; if (n === undefined) return; e.target.checked ? selected.add(n) : selected.delete(n); refreshAll() };
$('#all').onclick = () => { selected = new Set(groups.keys()); renderChips() };
$('#none').onclick = () => { selected = new Set(); renderChips() };
$('#sort').onchange = () => { saveSettings(); refreshOutputs() };
$('#firstOn').onchange = $('#firstName').oninput = () => { saveSettings(); refreshAll() };
$('#pcust').onchange = e => { previewCustomer = e.target.value; refreshOutputs() };
$('#v1').onclick = () => showPreview(1); $('#v2').onclick = () => showPreview(2);
function showPreview(n) {
  previewFile = n;
  $('#v1').setAttribute('aria-pressed', n === 1); $('#v2').setAttribute('aria-pressed', n === 2);
  $('#pcust').hidden = n !== 1;
  renderTopLines(); refreshOutputs();
}
$('#totOn').onchange = $('#totLb').oninput = () => { const t = previewFile === 1 ? TOT.A : TOT.B; t.on = $('#totOn').checked; t.label = $('#totLb').value; saveSettings(); refreshOutputs() };

// ---------- top lines editor ----------
function renderTopLines() {
  const arr = previewFile === 1 ? TOP.A : TOP.B, t = previewFile === 1 ? TOT.A : TOT.B;
  $('#totOn').checked = t.on; $('#totLb').value = t.label;
  $('#pvtop').innerHTML = arr.map((x, i) => { const n = i + 1; return `<div class="tl" role="group" aria-label="Top line ${n}">` +
    `<input type="text" data-i="${i}" data-f="left" placeholder="left" aria-label="Line ${n} left text" value="${esc(x.left)}">` +
    `<input type="text" class="c s-${esc(x.size)}" data-i="${i}" data-f="center" placeholder="center" aria-label="Line ${n} center text" value="${esc(x.center)}">` +
    `<input type="text" class="r" data-i="${i}" data-f="right" placeholder="right" aria-label="Line ${n} right text" value="${esc(x.right)}">` +
    `<select data-i="${i}" data-f="size" aria-label="Line ${n} style">${LINE_STYLE_OPTIONS.map(([v, l]) => `<option value="${v}" ${x.size === v ? 'selected' : ''}>${l}</option>`).join('')}</select>` +
    `<button type="button" data-s="${i}" title="Swap left and right" aria-label="Swap left and right on line ${n}">⇄</button>` +
    `<button type="button" data-u="${i}" data-m="-1" title="Move up" aria-label="Move line ${n} up" ${i === 0 ? 'disabled' : ''}>↑</button>` +
    `<button type="button" data-u="${i}" data-m="1" title="Move down" aria-label="Move line ${n} down" ${i === arr.length - 1 ? 'disabled' : ''}>↓</button>` +
    `<button type="button" data-d="${i}" title="Delete line" aria-label="Delete line ${n}">×</button></div>` }).join('') +
    '<button type="button" id="addtl">+ Add line</button>';
}
const editTopLine = t => { const arr = previewFile === 1 ? TOP.A : TOP.B, x = arr[+t.dataset.i]; if (!x || !t.dataset.f) return; x[t.dataset.f] = t.value; saveSettings(); if (t.dataset.f === 'size') { renderTopLines(); $(`#pvtop select[data-i="${t.dataset.i}"]`)?.focus() } };
$('#pvtop').oninput = e => { if (e.target.type === 'text') editTopLine(e.target) };
$('#pvtop').onchange = e => { if (e.target.tagName === 'SELECT') editTopLine(e.target) };
$('#pvtop').onclick = e => {
  const b = e.target.closest('button'); if (!b) return;
  const arr = previewFile === 1 ? TOP.A : TOP.B; let focus = null;
  if (b.id === 'addtl') { arr.push({ left: '', center: '', right: '', size: 'normal' }); focus = `input[data-i="${arr.length - 1}"][data-f="center"]` }
  else if (b.dataset.d !== undefined) { arr.splice(+b.dataset.d, 1); focus = '#addtl' }
  else if (b.dataset.s !== undefined) { const x = arr[+b.dataset.s];[x.left, x.right] = [x.right, x.left]; focus = `button[data-s="${b.dataset.s}"]` }
  else if (b.dataset.u !== undefined) { const i = +b.dataset.u, j = i + +b.dataset.m; if (j < 0 || j >= arr.length) return;[arr[i], arr[j]] = [arr[j], arr[i]]; focus = `button[data-u="${j}"][data-m="${b.dataset.m}"]:not(:disabled), button[data-u="${j}"]` }
  else return;
  saveSettings(); renderTopLines(); if (focus) $('#pvtop').querySelector(focus)?.focus();
};

// ---------- model shared by preview and Excel ----------
// The first tab (all customers) uses the plural header, matching the original paper layout.
const firstTabColumns = a => a.map(c => c.key === 'customer' && c.label === 'Customer Name' ? { ...c, label: 'Customers Name' } : c);
function allSelectedRows() { const idx = selectedNames().flatMap(n => groups.get(n)); if (!$('#sort').checked) idx.sort((a, b) => a - b); return idx.map(i => dataRows[i]) }
const customerRows = n => (groups.get(n) || []).map(i => dataRows[i]);

// Where the TOTAL label goes: the columns before the first summed one, or the first unsummed column.
function totalLayout(sums) {
  const n = sums.length, first = sums.findIndex(s => s !== null);
  if (first === -1) return { start: 0, end: n - 1 };
  if (first > 0) return { start: 0, end: first - 1 };
  const free = sums.findIndex(s => s === null);
  return free === -1 ? null : { start: free, end: free };
}
function buildModel(columns, rows, top, customer, total) {
  const cols = columns.filter(c => c.on), qi = cols.findIndex(c => c.key === 'qty'), ri = cols.findIndex(c => c.key === 'rate');
  const body = rows.map((row, i) => cols.map(c => {
    if (c.src === '#serial') return { v: i + 1 };
    if (c.src[0] === 'c') {
      let v = row[+c.src.slice(1)];
      if (v === '' || v == null) return { v: null };
      if (NUMERIC_KEYS.includes(c.key)) { const n = toNumber(v); if (n !== null) v = n }
      return { v };
    }
    return { v: null };
  }));
  if (qi >= 0 && ri >= 0) cols.forEach((c, j) => { if (c.src === '#formula') body.forEach(r => { r[j] = { v: num(r[qi].v) * num(r[ri].v), formula: true } }) });
  const sums = cols.map((c, j) => c.sum ? body.reduce((s, r) => s + num(r[j].v), 0) : null);
  const rep = s => String(s || '').replace(/\{customer\}/gi, customer || '');
  return {
    cols, body, sums, qi, ri, total, layout: totalLayout(sums),
    top: top.map(t => ({ left: rep(t.left), center: rep(t.center), right: rep(t.right), size: t.size })).filter(t => t.left || t.center || t.right)
  };
}
const fmt = (c, v) => v == null ? '' : v instanceof Date ? v.toLocaleDateString() : (DECIMAL_KEYS.includes(c.key) && typeof v === 'number') ? v.toFixed(2) : String(v);

function columnWarnings(cols, total) {
  const on = cols.filter(c => c.on), w = [];
  if (!on.length) return ['No columns are ticked, so the sheet will be empty.'];
  const has = k => on.some(c => c.key === k);
  if (on.some(c => c.src === '#formula') && (!has('qty') || !has('rate'))) w.push('Amount uses Qty × Rate, but the ' + (!has('qty') ? 'Quantity' : 'Rate') + ' column is not ticked, so Amount stays empty.');
  const sums = on.map(c => c.sum ? 0 : null);
  if (total.on && !totalLayout(sums)) w.push('Every column is added to the total, so there is no space for the "' + total.label + '" label. Untick Σ on one column.');
  return w;
}
function refreshOutputs() {
  [['#wA', colsA, TOT.A], ['#wB', colsB, TOT.B]].forEach(([s, c, t]) => { $(s).textContent = headers.length ? columnWarnings(c, t).join(' ') : '' });
  renderPreview();
}
function renderPreview() {
  const box = $('#pvtab');
  if (!selectedNames().length) { box.innerHTML = '<div class="mut c">Upload a file and select customers to see the preview.</div>'; return }
  const one = previewFile === 1, all = !one || previewCustomer === '*', rows = all ? allSelectedRows() : customerRows(previewCustomer);
  const m = buildModel(one ? (all ? firstTabColumns(colsA) : colsA) : colsB, rows, [], one && !all ? previewCustomer : '', one ? TOT.A : TOT.B), n = m.cols.length;
  if (!n) { box.innerHTML = '<div class="mut c">No columns ticked.</div>'; return }
  let h = '<table><caption class="sr">Preview of the sheet</caption><thead><tr>' + m.cols.map(c => `<th scope="col">${esc(c.label)}</th>`).join('') + '</tr></thead><tbody>';
  m.body.slice(0, PREVIEW_LIMIT).forEach(r => { h += '<tr>' + r.map((x, j) => `<td>${esc(fmt(m.cols[j], x.v))}</td>`).join('') + '</tr>' });
  if (m.total.on) {
    h += '<tr class="tot">';
    for (let j = 0; j < n; j++) {
      if (m.layout && j === m.layout.start) { const span = m.layout.end - m.layout.start + 1; h += `<td${span > 1 ? ` colspan="${span}"` : ''}>${esc(m.total.label)}</td>`; j = m.layout.end; continue }
      h += `<td>${m.sums[j] === null ? '' : esc(fmt(m.cols[j], m.sums[j]))}</td>`;
    }
    h += '</tr>';
  }
  h += '</tbody></table>' + (rows.length > PREVIEW_LIMIT ? `<div class="mut c">Showing first ${PREVIEW_LIMIT} of ${rows.length} rows. The file will have all rows.</div>` : '');
  box.innerHTML = h;
}

// ---------- Excel writer ----------
function colLetter(n) { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26) } return s }
function sheetName(n, used) {
  const b = String(n).replace(/[\\\/\?\*\[\]:]/g, ' ').trim().replace(/^'+|'+$/g, '').slice(0, 31) || 'Unknown';
  let s = b, k = 2; while (used.has(s.toLowerCase())) { const x = ' (' + k + ')'; s = b.slice(0, 31 - x.length) + x; k++ }
  used.add(s.toLowerCase()); return s;
}
// Display width: Chinese/Japanese/Korean and other wide characters take two columns.
const textWidth = s => { let w = 0; for (const ch of String(s)) w += ch.codePointAt(0) >= 0x1100 && /[ᄀ-ᅟ⺀-꓏가-힣豈-﫿︰-﹏＀-｠￠-￦]/.test(ch) ? 2 : 1; return w };

function writeTopLine(ws, r, line, n, font) {
  const put = (a, b, val, horizontal) => { if (b > a) ws.mergeCells(r, a, r, b); const c = ws.getCell(r, a); c.value = val; c.alignment = { horizontal, vertical: 'middle' }; c.font = font };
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
function fillSheet(ws, m) {
  const cols = m.cols, n = cols.length; if (!n) return;
  const bd = { style: 'thin' }, BORDER = { top: bd, left: bd, bottom: bd, right: bd }, YELLOW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } }, CENTER = { horizontal: 'center', vertical: 'middle', wrapText: true };
  let r = 1;
  m.top.forEach(t => { const st = LINE_STYLES[t.size] || LINE_STYLES.normal; writeTopLine(ws, r, t, n, { size: st.sz, bold: !!st.b, italic: !!st.i }); ws.getRow(r).height = st.h; r++ });
  const headerRow = r;
  cols.forEach((c, j) => { const x = ws.getCell(r, j + 1); x.value = c.label; x.font = { bold: true }; x.fill = YELLOW; x.border = BORDER; x.alignment = CENTER });
  ws.getRow(r).height = 32; r++;
  const first = r;
  m.body.forEach(row => {
    cols.forEach((c, j) => {
      const x = ws.getCell(r, j + 1), d = row[j]; x.border = BORDER; x.alignment = CENTER;
      if (DECIMAL_KEYS.includes(c.key)) x.numFmt = '0.00';
      if (d.formula) x.value = { formula: `N(${colLetter(m.qi + 1)}${r})*N(${colLetter(m.ri + 1)}${r})`, result: d.v };
      else { x.value = d.v; if (d.v instanceof Date) x.numFmt = 'dd/mm/yyyy' }
    });
    ws.getRow(r).height = 28; r++;
  });
  if (m.total.on) {
    const last = r - 1;
    cols.forEach((c, j) => { const x = ws.getCell(r, j + 1); x.fill = YELLOW; x.border = BORDER; x.alignment = CENTER; x.font = { bold: true } });
    if (m.layout) { if (m.layout.end > m.layout.start) ws.mergeCells(r, m.layout.start + 1, r, m.layout.end + 1); ws.getCell(r, m.layout.start + 1).value = m.total.label }
    cols.forEach((c, j) => {
      if (m.sums[j] === null) return; const x = ws.getCell(r, j + 1);
      if (DECIMAL_KEYS.includes(c.key)) x.numFmt = '0.00';
      x.value = last >= first ? { formula: `SUM(${colLetter(j + 1)}${first}:${colLetter(j + 1)}${last})`, result: m.sums[j] } : 0;
    });
    ws.getRow(r).height = 26;
  }
  cols.forEach((c, j) => {
    let w = textWidth(c.label);
    m.body.slice(0, 200).forEach(row => { const v = row[j].v; w = Math.max(w, v instanceof Date ? 10 : textWidth(fmt(c, v))) });
    ws.getColumn(j + 1).width = Math.min(40, Math.max(11, w + 3));
  });
  ws.views = [{ state: 'frozen', ySplit: headerRow }];
}
function saveFile(filename, data) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  a.download = filename; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}
async function buildFile(which) {
  const wb = new ExcelJS.Workbook();
  if (which === 1) {
    const used = new Set();
    if ($('#firstOn').checked) fillSheet(wb.addWorksheet(sheetName($('#firstName').value || 'All customers', used)), buildModel(firstTabColumns(colsA), allSelectedRows(), TOP.A, '', TOT.A));
    selectedNames().forEach(n => fillSheet(wb.addWorksheet(sheetName(n, used)), buildModel(colsA, customerRows(n), TOP.A, n, TOT.A)));
  } else fillSheet(wb.addWorksheet('All Customers'), buildModel(colsB, allSelectedRows(), TOP.B, '', TOT.B));
  saveFile(fileBase + (which === 1 ? ' - customer tabs' : ' - all customers') + '.xlsx', await wb.xlsx.writeBuffer());
}
async function download(list) {
  if (busy) return;
  if (list.some(w => !(w === 1 ? colsA : colsB).some(c => c.on))) { setMsg('Tick at least one column for each file you download.', true); return }
  busy = true; refreshAll(); setMsg('Creating file…');
  try {
    for (let i = 0; i < list.length; i++) { if (i) await new Promise(r => setTimeout(r, 600)); await buildFile(list[i]) }
    setMsg(list.length > 1 ? 'Done. Both files were downloaded. If only one appeared, allow multiple downloads for this site.' : 'Done.');
  } catch (e) { setMsg('Could not create the file: ' + ((e && e.message) || e), true) }
  finally { busy = false; refreshAll() }
}
$('#d1').onclick = () => download([1]); $('#d2').onclick = () => download([2]); $('#d3').onclick = () => download([1, 2]);
showPreview(1);

// ---------- saved work (IndexedDB, this browser only) ----------
function openDb() { return new Promise((ok, no) => { try { const q = indexedDB.open('xsplit', 1); q.onupgradeneeded = () => q.result.createObjectStore('w', { keyPath: 'id' }); q.onsuccess = () => ok(q.result); q.onerror = () => no(q.error) } catch (e) { no(e) } }) }
async function tx(mode, fn) { const d = await openDb(); return new Promise((ok, no) => { const t = d.transaction('w', mode), r = fn(t.objectStore('w')); t.oncomplete = () => ok(r && r.result); t.onerror = () => no(t.error); t.onabort = () => no(t.error) }) }
const dbPut = r => tx('readwrite', s => s.put(r)), dbGet = id => tx('readonly', s => s.get(id)), dbAll = () => tx('readonly', s => s.getAll()), dbDel = id => tx('readwrite', s => s.delete(id));
function snapshot(id, name) { return { id, name, ts: Date.now(), fname: fileBase, buf: fileBuffer, sheet: $('#sheet').value, hrow: $('#hrow').value, ccol: headers[+$('#ccol').value], sel: [...selected], S: JSON.parse(JSON.stringify(settings)) } }
function scheduleAutosave() { if (!fileBuffer) return; clearTimeout(autosaveTimer); autosaveTimer = setTimeout(() => dbPut(snapshot('last', '')).catch(() => { }), 500) }
function restore(r) {
  openBuffer(r.buf, r.fname);
  $('#sheet').value = r.sheet; $('#hrow').value = r.hrow;
  settings = r.S || {}; TOP.A = settings.topA || defaultTopFile1(); TOP.B = settings.topB || defaultTopFile2(); TOT.A = settings.totA || defaultTotal1(); TOT.B = settings.totB || defaultTotal2();
  $('#sort').checked = settings.sort !== false; $('#firstOn').checked = settings.firstOn !== false; $('#firstName').value = settings.firstName || DEFAULT_FIRST_TAB;
  pendingRestore = { ccol: r.ccol, sel: r.sel }; loadSheet(); showPreview(previewFile);
}
async function renderSavedList() {
  let a = []; try { a = (await dbAll()).filter(r => r.id !== 'last').sort((x, y) => y.ts - x.ts) } catch (e) { }
  $('#svlist').innerHTML = a.length ? a.map(r => `<div class="sv"><div><b>${esc(r.name)}</b><div class="mut">${esc(r.fname)} · ${esc(new Date(r.ts).toLocaleString())}</div></div><button type="button" data-l="${esc(r.id)}" aria-label="Load ${esc(r.name)}">Load</button><button type="button" data-x="${esc(r.id)}" aria-label="Delete ${esc(r.name)}">Delete</button></div>`).join('') : '<div class="mut">Nothing saved yet.</div>';
}
// Two-step confirm for destructive buttons: first click arms, second click within 3 s runs.
function armed(b, prompt) {
  if (b.dataset.arm) { clearTimeout(+b.dataset.arm); delete b.dataset.arm; b.textContent = b.dataset.txt; return true }
  b.dataset.txt = b.textContent; b.textContent = prompt;
  b.dataset.arm = setTimeout(() => { delete b.dataset.arm; b.textContent = b.dataset.txt }, 3000);
  return false;
}
$('#svname').oninput = () => { const b = $('#svbtn'); if (b.dataset.arm) { clearTimeout(+b.dataset.arm); delete b.dataset.arm; b.textContent = b.dataset.txt } };
$('#svbtn').onclick = async () => {
  const b = $('#svbtn'), n = $('#svname').value.trim() || (fileBase + ' ' + new Date().toLocaleDateString()), id = 's:' + n.toLowerCase();
  try {
    if (!b.dataset.arm && await dbGet(id)) { armed(b, 'Click again to replace'); setSaveMsg('A copy named "' + n + '" already exists.'); return }
    if (b.dataset.arm) armed(b);
    saveSettings(); await dbPut(snapshot(id, n)); setSaveMsg('Saved: ' + n); renderSavedList();
  } catch (e) { setSaveMsg('Could not save in this browser. Storage may be full or blocked.') }
};
$('#svlist').onclick = async e => {
  const b = e.target.closest('button'); if (!b) return;
  if (b.dataset.l !== undefined) {
    try { const r = await dbGet(b.dataset.l); if (!r) { setSaveMsg('That saved copy no longer exists.'); renderSavedList(); return } restore(r); setSaveMsg('Loaded: ' + r.name) }
    catch (x) { setSaveMsg('Could not load this saved copy. The file inside it may be damaged.') }
  } else if (b.dataset.x !== undefined && armed(b, 'Click again to delete')) {
    try { await dbDel(b.dataset.x) } catch (x) { setSaveMsg('Could not delete this saved copy.') }
    renderSavedList();
  }
};
$('#newbtn').onclick = async e => {
  if (!armed(e.currentTarget, 'Click again to clear')) return;
  clearTimeout(autosaveTimer); try { await dbDel('last') } catch (x) { } location.reload();
};
(async () => {
  renderSavedList();
  if (!libsReady) return;
  try { const r = await dbGet('last'); if (r && r.buf) { restore(r); setSaveMsg('Restored your last work: ' + r.fname) } }
  catch (e) { setSaveMsg('Could not restore your last work. Upload the file again.') }
})();