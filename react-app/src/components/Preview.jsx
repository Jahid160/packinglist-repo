import { PREVIEW_LIMIT } from '../lib/constants.js';
import { fmt } from '../lib/excel.js';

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

export default function Preview({ empty, model, rowCount }) {
  if (empty) {
    return <div className="mut c">{empty}</div>;
  }
  const n = model.cols.length;
  return (
    <>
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
          {model.body.slice(0, PREVIEW_LIMIT).map((r, i) => (
            <tr key={i}>
              {r.map((x, j) => (
                <td key={j}>{fmt(model.cols[j], x.v)}</td>
              ))}
            </tr>
          ))}
          {model.total.on && <tr className="tot">{totalCells(model, n)}</tr>}
        </tbody>
      </table>
      {rowCount > PREVIEW_LIMIT && (
        <div className="mut c">
          Showing first {PREVIEW_LIMIT} of {rowCount} rows. The file will have all rows.
        </div>
      )}
    </>
  );
}
