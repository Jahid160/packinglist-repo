import { colName } from '../lib/constants.js';

function sourceOptions(headers) {
  return [['', '— blank —'], ['#serial', 'Auto serial 1,2,3…'], ['#formula', 'Qty × Rate (formula)']]
    .concat(headers.map((h, i) => ['c' + i, h]))
    .map(([v, t]) => (
      <option key={v} value={v}>
        {v === '' ? '— blank —' : String(t)}
      </option>
    ));
}

export default function ColumnEditor({
  columns,
  headers,
  onChange,
  label,
  formula,
  onFormulaChange,
  formulaPreview,
}) {
  const setField = (i, field, value) => {
    onChange(columns.map((c, idx) => (idx === i ? { ...c, [field]: value } : c)));
  };

  const move = (i, delta) => {
    const j = i + delta;
    if (j < 0 || j >= columns.length) return;
    const next = columns.slice();
    [next[i], next[j]] = [next[j], next[i]];
    onChange(next);
  };

  const formulaChoices = columns.filter((c) => c.key !== 'amount' && c.key !== 'blank');
  if (formula)
    ['a', 'b'].forEach((k) => {
      if (formula[k] && !formulaChoices.some((c) => c.key === formula[k])) {
        const c = columns.find((x) => x.key === formula[k]);
        if (c) formulaChoices.push(c);
      }
    });

  return (
    <div role="group" aria-label={label}>
      <div className="mr mh" aria-hidden="true">
        <span>Use</span>
        <span>Header</span>
        <span>Source</span>
        <span>Σ</span>
        <span></span>
        <span></span>
      </div>
      {columns.map((c, i) => {
        const n = colName(c);
        return (
          <div className="mr" key={c.key}>
            <input
              type="checkbox"
              aria-label={`Include ${n}`}
              checked={c.on}
              onChange={(e) => setField(i, 'on', e.target.checked)}
            />
            <input
              type="text"
              aria-label={`Header text for ${n}`}
              value={c.label}
              onChange={(e) => setField(i, 'label', e.target.value)}
            />
            <select
              aria-label={`Source column for ${n}`}
              value={c.src}
              onChange={(e) => setField(i, 'src', e.target.value)}
            >
              {sourceOptions(headers)}
            </select>
            <input
              type="checkbox"
              title="Add to total"
              aria-label={`Add ${n} to total`}
              checked={c.sum}
              onChange={(e) => setField(i, 'sum', e.target.checked)}
            />
            <button type="button" aria-label={`Move ${n} up`} disabled={i === 0} onClick={() => move(i, -1)}>
              ↑
            </button>
            <button
              type="button"
              aria-label={`Move ${n} down`}
              disabled={i === columns.length - 1}
              onClick={() => move(i, 1)}
            >
              ↓
            </button>
          </div>
        );
      })}
      {formula && onFormulaChange && (
        <div className="formula-row" role="group" aria-label={`${label} amount formula`}>
          <span className="mut">Amount (TK.) formula:</span>
          <select
            aria-label="First column to multiply for Amount"
            value={formula.a || ''}
            onChange={(e) => onFormulaChange({ ...formula, a: e.target.value })}
          >
            {formulaChoices.map((c) => (
              <option key={c.key} value={c.key}>
                {colName(c)}
                {c.on ? '' : ' (not included)'}
              </option>
            ))}
          </select>
          <span aria-hidden="true">×</span>
          <select
            aria-label="Second column to multiply for Amount"
            value={formula.b || ''}
            onChange={(e) => onFormulaChange({ ...formula, b: e.target.value })}
          >
            {formulaChoices.map((c) => (
              <option key={c.key} value={c.key}>
                {colName(c)}
                {c.on ? '' : ' (not included)'}
              </option>
            ))}
          </select>
          {formulaPreview ? (
            <code className="formula-preview" title="Excel formula in the Amount column for the first data row">
              {formulaPreview}
            </code>
          ) : (
            <span className="mut">Tick both columns to use the formula</span>
          )}
        </div>
      )}
    </div>
  );
}
