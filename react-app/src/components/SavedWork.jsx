import { useEffect, useRef, useState } from 'react';

export default function SavedWork({ items, saveMsg, canSave, onSave, onLoad, onDelete, onClear }) {
  const [name, setName] = useState('');
  const [confirmSave, setConfirmSave] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(null);
  const [confirmClear, setConfirmClear] = useState(false);
  const saveTimer = useRef(null);
  const deleteTimer = useRef(null);
  const clearTimer = useRef(null);

  useEffect(
    () => () => {
      clearTimeout(saveTimer.current);
      clearTimeout(deleteTimer.current);
      clearTimeout(clearTimer.current);
    },
    [],
  );

  useEffect(() => {
    setConfirmSave(false);
    clearTimeout(saveTimer.current);
  }, [name]);

  async function handleSave() {
    const result = await onSave(name, confirmSave);
    if (result && result.needsConfirm) {
      setConfirmSave(true);
      clearTimeout(saveTimer.current);
      saveTimer.current = setTimeout(() => setConfirmSave(false), 3000);
    } else {
      setConfirmSave(false);
    }
  }

  async function handleDelete(id) {
    if (confirmDelete === id) {
      clearTimeout(deleteTimer.current);
      setConfirmDelete(null);
      await onDelete(id);
    } else {
      setConfirmDelete(id);
      clearTimeout(deleteTimer.current);
      deleteTimer.current = setTimeout(() => setConfirmDelete(null), 3000);
    }
  }

  function handleClear() {
    if (confirmClear) {
      clearTimeout(clearTimer.current);
      setConfirmClear(false);
      onClear();
    } else {
      setConfirmClear(true);
      clearTimeout(clearTimer.current);
      clearTimer.current = setTimeout(() => setConfirmClear(false), 3000);
    }
  }

  return (
    <section className="card" aria-labelledby="h-saved">
      <h2 id="h-saved">Saved work</h2>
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
          onChange={(e) => setName(e.target.value)}
        />
        <button id="svbtn" type="button" disabled={!canSave} onClick={handleSave}>
          {confirmSave ? 'Click again to replace' : 'Save'}
        </button>
        <button id="newbtn" type="button" onClick={handleClear}>
          {confirmClear ? 'Click again to clear' : 'Clear current file'}
        </button>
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
              <button type="button" aria-label={`Delete ${r.name}`} onClick={() => handleDelete(r.id)}>
                {confirmDelete === r.id ? 'Click again to delete' : 'Delete'}
              </button>
            </div>
          ))
        ) : (
          <div className="mut">Nothing saved yet.</div>
        )}
      </div>
    </section>
  );
}
