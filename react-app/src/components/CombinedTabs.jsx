import { useState } from 'react';
import { combinedTabName } from '../lib/constants.js';

export default function CombinedTabs({ tabs, customers, onChange, onAdd }) {
  const [search, setSearch] = useState({});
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

  return (
    <>
      {tabs.map((tab, i) => {
        const effective = tab.customers.filter((n) => customers.includes(n));
        const name = combinedTabName(tab, effective);
        const query = queryFor(tab.id);
        const visible = query
          ? customers.filter((n) => n.toLowerCase().includes(query) || tab.customers.includes(n))
          : customers;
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
                visible.length ? (
                  visible.map((n) => {
                    const checked = tab.customers.includes(n);
                    const usedElsewhere = tabs.some((t, j) => j !== i && t.customers.includes(n));
                    return (
                      <label className="chip" key={n} title={usedElsewhere && !checked ? 'Already in another combined tab' : undefined}>
                        <input
                          type="checkbox"
                          checked={checked}
                          disabled={usedElsewhere && !checked}
                          onChange={(e) => toggleCustomer(i, n, e.target.checked)}
                        />
                        {n}
                      </label>
                    );
                  })
                ) : (
                  <span className="mut">No customers match “{search[tab.id]}”.</span>
                )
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
