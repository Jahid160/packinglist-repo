export function openDb() {
  return new Promise((ok, no) => {
    try {
      const q = indexedDB.open('xsplit', 2);
      q.onupgradeneeded = (e) => {
        const db = q.result;
        if (!db.objectStoreNames.contains('w')) db.createObjectStore('w', { keyPath: 'id' });
        let meta = db.objectStoreNames.contains('m') ? q.transaction.objectStore('m') : null;
        if (!meta) meta = db.createObjectStore('m', { keyPath: 'id' });
        // Migrate metadata for records saved by version 1 (full record in 'w').
        if (e.oldVersion === 1) {
          q.transaction.objectStore('w').openCursor().onsuccess = (ev) => {
            const cur = ev.target.result;
            if (!cur) return;
            const v = cur.value;
            meta.put({ id: v.id, name: v.name, ts: v.ts, fname: v.fname });
            cur.continue();
          };
        }
      };
      q.onsuccess = () => ok(q.result);
      q.onerror = () => no(q.error);
    } catch (e) {
      no(e);
    }
  });
}

function store(name, mode, fn) {
  return openDb().then(
    (d) =>
      new Promise((ok, no) => {
        const t = d.transaction(name, mode);
        const r = fn(t.objectStore(name));
        t.oncomplete = () => ok(r && r.result);
        t.onerror = () => no(t.error);
        t.onabort = () => no(t.error);
      }),
  );
}

function writeRecord(record) {
  return openDb().then(
    (d) =>
      new Promise((ok, no) => {
        const t = d.transaction(['w', 'm'], 'readwrite');
        t.objectStore('w').put(record);
        t.objectStore('m').put({ id: record.id, name: record.name, ts: record.ts, fname: record.fname });
        t.oncomplete = () => ok(true);
        t.onerror = () => no(t.error);
        t.onabort = () => no(t.error);
      }),
  );
}

export const dbPut = (record) => writeRecord(record);
export const dbGet = (id) => store('w', 'readonly', (s) => s.get(id));
export const dbAllMeta = () => store('m', 'readonly', (s) => s.getAll());
export async function dbDel(id) {
  await store('w', 'readwrite', (s) => s.delete(id));
  await store('m', 'readwrite', (s) => s.delete(id));
}
