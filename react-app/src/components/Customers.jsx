export default function Customers({ groups, selected, onToggle, onSelectAll, onSelectNone }) {
  return (
    <>
      <div className="row">
        <button type="button" id="all" onClick={onSelectAll}>
          Select all
        </button>
        <button type="button" id="none" onClick={onSelectNone}>
          Select none
        </button>
      </div>
      <div className="chips" id="chips" role="group" aria-label="Customers to include">
        {[...groups].map(([name, rows]) => (
          <label className="chip" key={name}>
            <input
              type="checkbox"
              checked={selected.has(name)}
              onChange={(e) => onToggle(name, e.target.checked)}
            />
            {name} <span aria-label={`${rows.length} rows`}>{rows.length}</span>
          </label>
        ))}
      </div>
    </>
  );
}
