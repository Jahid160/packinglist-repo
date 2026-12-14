import { useState } from 'react';
import { PREVIEW_LIMIT } from '../lib/constants.js';
import { fmt, mergeRuns } from '../lib/excel.js';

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
              <tr key={i}>
                {r.map((x, j) =>
                  j === serialCol && hidden.has(i) ? null : (
                    <td key={j} rowSpan={j === serialCol && spans.has(i) ? spans.get(i) : undefined}>
                      {fmt(model.cols[j], x.v)}
                    </td>
                  ),
                )}
              </tr>
            ))}
            {model.total.on && <tr className="tot">{totalCells(model, n)}</tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}
