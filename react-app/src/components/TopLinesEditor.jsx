import { LINE_STYLE_OPTIONS } from '../lib/constants.js';

export default function TopLinesEditor({ lines, onChange }) {
  const edit = (i, field, value) => {
    onChange(lines.map((x, idx) => (idx === i ? { ...x, [field]: value } : x)));
  };

  const addLine = () => onChange([...lines, { left: '', center: '', right: '', size: 'normal' }]);

  const removeLine = (i) => onChange(lines.filter((_, idx) => idx !== i));

  const swap = (i) => {
    onChange(lines.map((x, idx) => (idx === i ? { ...x, left: x.right, right: x.left } : x)));
  };

  const move = (i, delta) => {
    const j = i + delta;
    if (j < 0 || j >= lines.length) return;
    const next = lines.slice();
    [next[i], next[j]] = [next[j], next[i]];
    onChange(next);
  };

  return (
    <>
      {lines.map((x, i) => {
        const n = i + 1;
        return (
          <div className="tl" role="group" aria-label={`Top line ${n}`} key={i}>
            <input
              type="text"
              placeholder="left"
              aria-label={`Line ${n} left text`}
              value={x.left}
              onChange={(e) => edit(i, 'left', e.target.value)}
            />
            <input
              type="text"
              className={`c s-${x.size}`}
              placeholder="center"
              aria-label={`Line ${n} center text`}
              value={x.center}
              onChange={(e) => edit(i, 'center', e.target.value)}
            />
            <input
              type="text"
              className="r"
              placeholder="right"
              aria-label={`Line ${n} right text`}
              value={x.right}
              onChange={(e) => edit(i, 'right', e.target.value)}
            />
            <select
              aria-label={`Line ${n} style`}
              value={x.size}
              onChange={(e) => edit(i, 'size', e.target.value)}
            >
              {LINE_STYLE_OPTIONS.map(([v, l]) => (
                <option key={v} value={v}>
                  {l}
                </option>
              ))}
            </select>
            <button type="button" title="Swap left and right" aria-label={`Swap left and right on line ${n}`} onClick={() => swap(i)}>
              ⇄
            </button>
            <button type="button" title="Move up" aria-label={`Move line ${n} up`} disabled={i === 0} onClick={() => move(i, -1)}>
              ↑
            </button>
            <button
              type="button"
              title="Move down"
              aria-label={`Move line ${n} down`}
              disabled={i === lines.length - 1}
              onClick={() => move(i, 1)}
            >
              ↓
            </button>
            <button type="button" title="Delete line" aria-label={`Delete line ${n}`} onClick={() => removeLine(i)}>
              ×
            </button>
          </div>
        );
      })}
      <button type="button" onClick={addLine}>
        + Add line
      </button>
    </>
  );
}
