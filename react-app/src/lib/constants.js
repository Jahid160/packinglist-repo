export const STORAGE_KEY = 'xsplit3';
export const DEFAULT_FIRST_TAB = 'CRTN & ACCS LIST';
export const DEFAULT_FIRST_TAB_COLOR = '#ff0000';
export const DEFAULT_COL_WIDTH = 10;
export const PREVIEW_LIMIT = 60;
export const NUMERIC_KEYS = ['qty', 'rate', 'weight', 'amount']; // stored as real numbers so Excel formulas work
export const DECIMAL_KEYS = ['weight', 'amount']; // shown with two decimals
export const SUM_BY_DEFAULT = ['qty', 'weight', 'amount'];

export const FILE1_COLUMNS = [
  ['serial', 'S.L NO.'],
  ['blank', ''],
  ['crtn', 'Crtn No.'],
  ['supplier', 'Supplier Name'],
  ['customer', 'Customer Name'],
  ['product', 'Products Name'],
  ['qty', 'Quantity (Pcs.)'],
  ['weight', 'New Weight'],
  ['rate', 'Rate (Tk.)'],
  ['amount', 'Amount (TK.)'],
];

export const FILE2_COLUMNS = [
  ['serial', 'S.L NO.'],
  ['blank', ''],
  ['crtn', 'Crtn No.'],
  ['supplier', 'Supplier Name'],
  ['customer', 'Customers Name'],
  ['mobile', 'Customer Mobile'],
  ['attrs', 'Customer Attrs'],
  ['product', 'Products Name'],
  ['qty', 'Quantity (Pcs.)'],
  ['weight', 'New Weight'],
  ['rate', 'Rate (Tk.)'],
  ['amount', 'Amount (TK.)'],
];

// Header text in the source file that identifies each column automatically.
export const HEADER_PATTERNS = {
  crtn: /箱号/,
  supplier: /sender/i,
  customer: /receiver/i,
  mobile: /units|电话/i,
  product: /descri/i,
  qty: /quantit/i,
  weight: /weight/i,
  rate: /\brate\b|price|单价|价格/i,
};

export const LINE_STYLES = {
  big: { sz: 26, b: 1, i: 0, h: 40 },
  title: { sz: 20, b: 0, i: 1, h: 30 },
  sub: { sz: 13, b: 1, i: 1, h: 22 },
  small: { sz: 11, b: 0, i: 1, h: 20 },
  bold: { sz: 12, b: 1, i: 0, h: 22 },
  normal: { sz: 12, b: 0, i: 0, h: 20 },
};

export const LINE_STYLE_OPTIONS = [
  ['big', 'Big bold title'],
  ['title', 'Title italic'],
  ['sub', 'Bold italic'],
  ['small', 'Small italic'],
  ['bold', 'Bold'],
  ['normal', 'Normal'],
];

export const defaultTopFile1 = () => [
  { left: '', center: 'PACKING LIST', right: '', size: 'big' },
  { left: 'Shipment Date:', center: '', right: 'Shipment/Ctns.', size: 'bold' },
];

export const defaultTopFile2 = () => [
  { left: '', center: 'Green Telecom & Air Cargo', right: '', size: 'title' },
  { left: '', center: 'All kinds of mobile accessories & hardware repairing', right: '', size: 'sub' },
  { left: '', center: 'Device data cable whole seller & retailer', right: '', size: 'sub' },
  { left: '', center: 'Shop # 32: B.B Square Patal Sharak Market Gulistan, Dhaka-1000', right: '', size: 'small' },
  { left: 'Shipment Date:', center: '', right: 'Shipment/Ctns.', size: 'bold' },
  { left: '', center: 'Cartons & Accessories list', right: '', size: 'sub' },
];

export const defaultTotal1 = () => ({ on: true, label: 'TOTAL' });
export const defaultTotal2 = () => ({ on: false, label: 'TOTAL' });
export const defaultFormula = () => ({ a: 'qty', b: 'rate' });

export function loadSettings() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
  } catch {
    return {};
  }
}

export function guessSource(key, headers) {
  if (key === 'serial') return '#serial';
  if (key === 'amount') return '#formula';
  if (HEADER_PATTERNS[key]) {
    const i = headers.findIndex((h) => HEADER_PATTERNS[key].test(h));
    return i >= 0 ? 'c' + i : '';
  }
  return '';
}

// Builds the column list from a template, applying saved labels, sources and order.
export function buildColumns(template, savedKey, headers, settings) {
  const saved = settings[savedKey] || [];
  const byKey = new Map(saved.map((x) => [x.key, x]));
  const out = template.map(([key, label]) => ({
    key,
    label,
    on: true,
    src: guessSource(key, headers),
    sum: SUM_BY_DEFAULT.includes(key),
  }));
  out.forEach((c) => {
    const x = byKey.get(c.key);
    if (!x) return;
    c.label = x.label;
    c.on = x.on;
    if (x.sum !== undefined) c.sum = x.sum;
    if (x.sn === '' || (x.sn && x.sn[0] === '#')) c.src = x.sn;
    else {
      const i = headers.indexOf(x.sn);
      if (i >= 0) c.src = 'c' + i;
    }
  });
  if (saved.length) {
    const order = (k) => {
      const i = saved.findIndex((x) => x.key === k);
      if (i >= 0) return i;
      for (let q = template.findIndex((t) => t[0] === k) - 1; q >= 0; q--) {
        const j = saved.findIndex((x) => x.key === template[q][0]);
        if (j >= 0) return j + 0.5;
      }
      return -1;
    };
    out.sort((a, b) => order(a.key) - order(b.key));
  }
  return out;
}

// Saves the source as the header text (or #serial / #formula), so it survives a different file.
export function packColumns(cols, headers) {
  return cols.map((x) => ({
    key: x.key,
    label: x.label,
    on: x.on,
    sum: x.sum,
    sn: x.src[0] === 'c' ? headers[+x.src.slice(1)] : x.src,
  }));
}

export const colName = (c) => c.label || 'column ' + c.key;

// Name shown for a combined customer tab. Empty/custom name falls back to "A & B".
export function combinedTabName(tab, customers) {
  const explicit = (tab.name || '').trim();
  if (tab.nameEdited && explicit) return explicit;
  const names = (customers || tab.customers || []).filter(Boolean);
  return names.length ? names.join(' & ').slice(0, 31) : 'Combined tab';
}

export const esc = (s) =>
  String(s).replace(
    /[&<>"']/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]),
  );
