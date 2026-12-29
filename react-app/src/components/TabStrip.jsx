// Mock of the worksheet tabs at the bottom of Excel for File 1,
// so the chosen tab color can be seen before downloading.
function readableText(hex) {
  const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || ''));
  if (!m) return undefined;
  const n = parseInt(m[1], 16);
  const r = (n >> 16) & 255;
  const g = (n >> 8) & 255;
  const b = n & 255;
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255 > 0.6 ? '#111' : '#fff';
}

export default function TabStrip({ tabs, color, active, onPick }) {
  if (!tabs || !tabs.length) return null;
  return (
    <div className="tabstrip" role="tablist" aria-label="File 1 worksheet tabs">
      {tabs.map((t) => {
        const on = t.key === active;
        const tabColor = t.color !== undefined ? t.color : color;
        const fg = tabColor ? readableText(tabColor) : undefined;
        return (
          <button
            type="button"
            role="tab"
            key={t.key}
            aria-selected={on}
            className={'tab' + (on ? ' tab-on' : '')}
            style={tabColor ? { background: tabColor, color: fg } : undefined}
            title={t.name}
            onClick={() => onPick && onPick(t.key)}
          >
            {t.name}
          </button>
        );
      })}
    </div>
  );
}
