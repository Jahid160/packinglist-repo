import { useState } from 'react';

export default function SavedWork({ items, saveMsg, canSave, onSave, onLoad, onDelete, onClear, collapsed, onToggle }) {
  const [name, setName] = useState('');
  const [confirmSave, setConfirmSave] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(null);
  const [confirmClear, setConfirmClear] = useState(false);

  async function handleSave() {
    const result = await onSave(name, confirmSave);
    if (!result || !result.needsConfirm) setConfirmSave(false);
    else setConfirmSave(true);
  }

  function doDelete(id) {
    setConfirmDelete(null);
    onDelete(id);
  }

  function handleClear() {
    if (confirmClear) {
      setConfirmClear(false);
      onClear();
    } else {
      setConfirmClear(true);
    }
  }

  return (
    <section className="card" aria-labelledby="h-saved">
      <h2 id="h-saved" className="card-head">
        <span>Saved work</span>
        <button
          type="button"
          className="sec-toggle"
          aria-expanded={!collapsed}
          aria-controls="sec-saved"
          aria-label={collapsed ? 'Expand Saved work section' : 'Collapse Saved work section'}
          title={collapsed ? 'Expand' : 'Collapse'}
          onClick={onToggle}
        >
          {collapsed ? '▸' : '▾'}
        </button>
      </h2>
      <div id="sec-saved" hidden={collapsed}>
      <p className="mut">
        Your last work comes back automatically after a reload. You can also save named copies (file, column
        settings, selected customers) and delete them. Everything stays only in this browser.
      </p>
      <div className="row">
        <label className="sr" htmlFor="svname">
          Name for saved copy
        </label>
        <input
          type="text"
          id="svname"
          placeholder="Name, for example Shipment 1915"
          value={name}
          onChange={(e) => {
            setName(e.target.value);
            setConfirmSave(false);
          }}
        />
        <button id="svbtn" type="button" disabled={!canSave} onClick={handleSave}>
          {confirmSave ? 'Replace saved copy' : 'Save'}
        </button>
        {confirmSave && (
          <button type="button" onClick={() => setConfirmSave(false)}>
            Cancel
          </button>
        )}
        <button id="newbtn" type="button" onClick={handleClear}>
          {confirmClear ? 'Confirm clear' : 'Clear current file'}
        </button>
        {confirmClear && (
          <button type="button" onClick={() => setConfirmClear(false)}>
            Cancel
          </button>
        )}
      </div>
      <div id="svmsg" className="mut" role="status" aria-live="polite">
        {saveMsg}
      </div>
      <div id="svlist">
        {items.length ? (
          items.map((r) => (
            <div className="sv" key={r.id}>
              <div>
                <b>{r.name}</b>
                <div className="mut">
                  {r.fname} · {new Date(r.ts).toLocaleString()}
                </div>
              </div>
              <button type="button" aria-label={`Load ${r.name}`} onClick={() => onLoad(r.id)}>
                Load
              </button>
              {confirmDelete === r.id ? (
                <>
                  <button type="button" aria-label={`Confirm delete ${r.name}`} onClick={() => doDelete(r.id)}>
                    Confirm delete
                  </button>
                  <button type="button" onClick={() => setConfirmDelete(null)}>
                    Cancel
                  </button>
                </>
              ) : (
                <button type="button" aria-label={`Delete ${r.name}`} onClick={() => setConfirmDelete(r.id)}>
                  Delete
                </button>
              )}
            </div>
          ))
        ) : (
          <div className="mut">Nothing saved yet.</div>
        )}
      </div>
      </div>
    </section>
  );
}
