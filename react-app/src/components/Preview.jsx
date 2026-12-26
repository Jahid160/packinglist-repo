import { useEffect, useState } from 'react';
import { PREVIEW_LIMIT } from '../lib/constants.js';
import { colLetter, fmt, mergeRuns, num } from '../lib/excel.js';

const LIMIT_OPTIONS = [25, 50, 60, 100, 250, 500, 1000, 2500];

function totalCells(m, n) {
  const cells = [];
  let j = 0;
  while (j < n) {
    if (m.layout && j === m.layout.start) {
      const span = m.layout.end - m.layout.start + 1;
      cells.push(
        <td key={j} colSpan={span > 1 ? span : undefined}>
          {m.total.label}
        </td>,
      );
      j = m.layout.end + 1;
      continue;
    }
    cells.push(<td key={j}>{m.sums[j] === null ? '' : fmt(m.cols[j], m.sums[j])}</td>);
    j++;
  }
  return cells;
}

export default function Preview({ empty, model, rowCount, mergeSerial }) {
  const [limit, setLimit] = useState(PREVIEW_LIMIT);
  const [test, setTest] = useState({});

  // Test values are temporary per preview table.
  useEffect(() => {
    setTest({});
  }, [model]);

  if (empty) {
    return <div className="mut c">{empty}</div>;
  }
  const n = model.cols.length;
  const total = model.body.length;
  const shown = limit === 'all' ? total : Math.min(limit, total);
  const hasOptions = !LIMIT_OPTIONS.includes(limit);
  const rows = model.body.slice(0, shown);
  const serialCol = mergeSerial ? model.cols.findIndex((c) => c.key === 'serial') : -1;
  const spans = new Map();
  const hidden = new Set();
  if (serialCol >= 0) {
    mergeRuns(rows, serialCol).forEach((run) => {
      spans.set(run.start, run.end - run.start + 1);
      for (let k = run.start + 1; k <= run.end; k++) hidden.add(k);
    });
  }
  const hasOwn = (obj, key) => Object.prototype.hasOwnProperty.call(obj, key);
  const testCols = new Set();
  if (model.qi >= 0) testCols.add(model.qi);
  if (model.ri >= 0) testCols.add(model.ri);
  const hasTest = Object.keys(test).length > 0;
  const testValue = (i, j) => {
    const k = i + ':' + j;
    if (hasOwn(test, k)) return test[k];
    const v = model.body[i][j] && model.body[i][j].v;
    return v == null ? '' : fmt(model.cols[j], v);
  };
  const testNumber = (i, j) => {
    const k = i + ':' + j;
    if (hasOwn(test, k)) return num(test[k]);
    return num(model.body[i][j] && model.body[i][j].v);
  };
  const rowTested = (i) => (model.qi >= 0 && hasOwn(test, i + ':' + model.qi)) || (model.ri >= 0 && hasOwn(test, i + ':' + model.ri));

  return (
    <>
      <div className="preview-bar row">
        <label className="inline">
          Rows to show:{' '}
          <select
            aria-label="Number of rows to show in the preview"
            value={limit}
            onChange={(e) => setLimit(e.target.value === 'all' ? 'all' : Number(e.target.value))}
          >
            {LIMIT_OPTIONS.map((v) => (
              <option value={v} key={v}>
                {v}
              </option>
            ))}
            {hasOptions && <option value={limit}>{limit}</option>}
            <option value="all">All rows</option>
          </select>
        </label>
        <span className="mut ">
          Showing {shown} of {rowCount} row{rowCount === 1 ? '' : 's'}.
          {shown < rowCount ? ' The file will have all rows.' : ''}
        </span>
        {hasTest && (
          <button type="button" onClick={() => setTest({})}>
            Clear test values
          </button>
        )}
      </div>
      <div className="formula-note mut">
        Amount formula: <code className="formula-preview">{model.formulaPreview || 'not set'}</code>
        {model.formulaPreview ? ' (first data row; cell letters follow your selected columns).' : ''}{' '}
        {model.qi >= 0 && model.ri >= 0 && (
          <>
            Type a number in the <b>{model.cols[model.qi].label}</b> or <b>{model.cols[model.ri].label}</b> cells
            below to test the Amount calculation. Test values are preview-only.
          </>
        )}
      </div>
      <div className="preview-scroll">
        <table>
          <caption className="sr">Preview of the sheet</caption>
          <thead>
            <tr>
              {model.cols.map((c, j) => (
                <th scope="col" key={j}>
                  {c.label}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i} className={rowTested(i) ? 'test-row' : undefined}>
                {r.map((x, j) => {
                  if (j === serialCol && hidden.has(i)) return null;
                  const rowNum = (model.top ? model.top.length : 0) + 2 + i;
                  const cellTitle = x.warnDoubleDot
                    ? 'Double dot (..) in a number cell. Use “Remove duplicate dots” above the preview to fix it.'
                    : x.formula && model.qi >= 0 && model.ri >= 0
                      ? `=${colLetter(model.qi + 1)}${rowNum}*${colLetter(model.ri + 1)}${rowNum}`
                      : undefined;
                  const isTestInput = testCols.has(j);
                  const isTestAmount = x.formula && rowTested(i) && model.qi >= 0 && model.ri >= 0;
                  const displayedValue = isTestAmount
                    ? fmt(model.cols[j], testNumber(i, model.qi) * testNumber(i, model.ri))
                    : fmt(model.cols[j], x.v);
                  return (
                    <td
                      key={j}
                      rowSpan={j === serialCol && spans.has(i) ? spans.get(i) : undefined}
                      className={
                        (x.warnDoubleDot ? 'dbl-dot' : '') +
                        (isTestInput ? ' test-cell' : '') +
                        (isTestAmount ? ' test-amount' : '')
                      }
                      title={
                        isTestInput
                          ? 'Test only: type any number to check the Amount calculation. Not saved.'
                          : cellTitle
                      }
                    >
                      {isTestInput ? (
                        <input
                          type="text"
                          inputMode="decimal"
                          className="pv-test-input"
                          aria-label={`Test value for ${model.cols[j].label}, row ${i + 1}`}
                          value={testValue(i, j)}
                          onChange={(e) =>
                            setTest((prev) => ({ ...prev, [i + ':' + j]: e.target.value }))
                          }
                        />
                      ) : (
                        displayedValue
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
            {model.total.on && <tr className="tot">{totalCells(model, n)}</tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}
