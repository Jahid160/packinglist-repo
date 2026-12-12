export function openDb() {
  return new Promise((ok, no) => {
    try {
      const q = indexedDB.open('xsplit', 1);
      q.onupgradeneeded = () => q.result.createObjectStore('w', { keyPath: 'id' });
      q.onsuccess = () => ok(q.result);
      q.onerror = () => no(q.error);
    } catch (e) {
      no(e);
    }
  });
}

async function tx(mode, fn) {
  const d = await openDb();
  return new Promise((ok, no) => {
    const t = d.transaction('w', mode);
    const r = fn(t.objectStore('w'));
    t.oncomplete = () => ok(r && r.result);
    t.onerror = () => no(t.error);
    t.onabort = () => no(t.error);
  });
}

export const dbPut = (record) => tx('readwrite', (s) => s.put(record));
export const dbGet = (id) => tx('readonly', (s) => s.get(id));
export const dbAll = () => tx('readonly', (s) => s.getAll());
export const dbDel = (id) => tx('readwrite', (s) => s.delete(id));
