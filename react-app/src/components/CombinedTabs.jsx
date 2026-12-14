import { useState } from 'react';
import { combinedTabName } from '../lib/constants.js';

export default function CombinedTabs({ tabs, customers, onChange, onAdd }) {
  const [search, setSearch] = useState({});
  const [showHidden, setShowHidden] = useState({});
  const [unlocked, setUnlocked] = useState({});
  const queryFor = (id) => (search[id] || '').trim().toLowerCase();

  const update = (index, patch) => {
    onChange(tabs.map((t, i) => (i === index ? { ...t, ...patch } : t)));
  };

  const toggleCustomer = (index, name, checked) => {
    const tab = tabs[index];
    const next = checked ? [...tab.customers, name] : tab.customers.filter((n) => n !== name);
    update(index, { customers: next });
  };

  const move = (index, delta) => {
    const j = index + delta;
    if (j < 0 || j >= tabs.length) return;
    const next = tabs.slice();
    [next[index], next[j]] = [next[j], next[index]];
    onChange(next);
  };

  const remove = (index) => onChange(tabs.filter((_, i) => i !== index));

  // A customer already used by another combined tab.
  const usedElsewhere = (index, name) => tabs.some((t, j) => j !== index && t.customers.includes(name));

  const isUnlocked = (tabId, name) => (unlocked[tabId] || []).includes(name);
  const setUnlock = (tabId, name, on) =>
    setUnlocked((s) => {
      const list = new Set(s[tabId] || []);
      if (on) list.add(name);
      else list.delete(name);
      return { ...s, [tabId]: [...list] };
    });

  return (
    <>
      {tabs.map((tab, i) => {
        const effective = tab.customers.filter((n) => customers.includes(n));
        const name = combinedTabName(tab, effective);
        const query = queryFor(tab.id);
        const match = (n) => !query || n.toLowerCase().includes(query) || tab.customers.includes(n);

        const mine = tab.customers.filter((n) => customers.includes(n));
        const others = customers.filter((n) => !tab.customers.includes(n) && !usedElsewhere(i, n));
        const hidden = customers.filter((n) => !tab.customers.includes(n) && usedElsewhere(i, n));
        const visible = [...mine, ...others].filter(match);
        const shownHidden = showHidden[tab.id] ? hidden.filter(match) : [];
        const nothingToShow = !visible.length && !shownHidden.length;

        return (
          <div className="ctab" key={tab.id}>
            <div className="row">
              <input
                type="text"
                value={name}
                maxLength={31}
                aria-label={`Name for combined tab ${i + 1}`}
                placeholder="Tab name"
                onChange={(e) => update(i, { name: e.target.value, nameEdited: e.target.value.trim() !== '' })}
              />
              <button
                type="button"
                title="Move up"
                aria-label={`Move combined tab ${i + 1} up`}
                disabled={i === 0}
                onClick={() => move(i, -1)}
              >
                ↑
              </button>
              <button
                type="button"
                title="Move down"
                aria-label={`Move combined tab ${i + 1} down`}
                disabled={i === tabs.length - 1}
                onClick={() => move(i, 1)}
              >
                ↓
              </button>
              <button
                type="button"
                title="Remove combined tab"
                aria-label={`Remove combined tab ${i + 1}`}
                onClick={() => remove(i)}
              >
                ×
              </button>
            </div>
            <input
              type="text"
              className="ctab-search"
              value={search[tab.id] || ''}
              placeholder="Search customers"
              aria-label={`Search customers for combined tab ${i + 1}`}
              onChange={(e) => setSearch((s) => ({ ...s, [tab.id]: e.target.value }))}
            />
            <div className="chips ctab-chips">
              {customers.length ? (
                <>
                  {visible.map((n) => (
                    <label className="chip" key={n}>
                      <input
                        type="checkbox"
                        checked={tab.customers.includes(n)}
                        onChange={(e) => toggleCustomer(i, n, e.target.checked)}
                      />
                      {n}
                    </label>
                  ))}
                  {hidden.length ? (
                    <button
                      type="button"
                      className="chip-toggle"
                      aria-pressed={!!showHidden[tab.id]}
                      title="Customers already used in another combined tab"
                      onClick={() => setShowHidden((s) => ({ ...s, [tab.id]: !s[tab.id] }))}
                    >
                      {showHidden[tab.id] ? 'Hide hidden' : 'Hidden (' + hidden.length + ')'}
                    </button>
                  ) : null}
                  {shownHidden.map((n) => {
                    const on = isUnlocked(tab.id, n);
                    return on ? (
                      <label className="chip chip-hidden" key={n} title="Used in another combined tab (enabled here)">
                        <input
                          type="checkbox"
                          checked={tab.customers.includes(n)}
                          onChange={(e) => toggleCustomer(i, n, e.target.checked)}
                        />
                        {n}
                      </label>
                    ) : (
                      <span className="chip chip-hidden" key={n} title="Used in another combined tab">
                        <input type="checkbox" checked={false} disabled />
                        {n}
                        <button
                          type="button"
                          className="chip-enable"
                          title="Enable this customer here"
                          onClick={() => setUnlock(tab.id, n, true)}
                        >
                          Enable
                        </button>
                      </span>
                    );
                  })}
                  {nothingToShow ? <span className="mut">No customers match “{search[tab.id]}”.</span> : null}
                </>
              ) : (
                <span className="mut">Select customers in step 2 to combine them.</span>
              )}
            </div>
            <div className="mut">
              {effective.length >= 2
                ? effective.length + ' customers in this tab'
                : effective.length === 1
                  ? 'Tick at least one more customer.'
                  : 'Tick two or more customers.'}
              {hidden.length && !showHidden[tab.id] ? ' ' + hidden.length + ' hidden (used in another tab).' : ''}
            </div>
          </div>
        );
      })}
      <button type="button" onClick={onAdd}>
        + Add combined tab
      </button>
    </>
  );
}
