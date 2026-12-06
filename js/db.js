// IndexedDB layer. Everything is all-or-nothing per transaction.

const DB_NAME = 'expenses-v2';
const DB_VERSION = 1;

export const STORES = ['entries', 'accounts', 'categories', 'settings'];

let opening = null;

export function open() {
  if (opening) return opening;
  opening = new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('entries')) {
        const s = db.createObjectStore('entries', { keyPath: 'id', autoIncrement: true });
        s.createIndex('dt', 'dt');
        s.createIndex('accountId', 'accountId');
      }
      if (!db.objectStoreNames.contains('accounts')) {
        db.createObjectStore('accounts', { keyPath: 'id', autoIncrement: true });
      }
      if (!db.objectStoreNames.contains('categories')) {
        db.createObjectStore('categories', { keyPath: 'id', autoIncrement: true });
      }
      if (!db.objectStoreNames.contains('settings')) {
        db.createObjectStore('settings', { keyPath: 'key' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
  return opening;
}

const reqP = (r) => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });

export async function getAll(store) {
  const db = await open();
  return reqP(db.transaction(store).objectStore(store).getAll());
}

/** Run fn(storeOrMap, tx) inside one readwrite transaction. Resolves after commit. */
export async function write(stores, fn) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(stores, 'readwrite');
    let out;
    tx.oncomplete = () => resolve(out);
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error || new Error('The change was cancelled'));
    try {
      const s = Array.isArray(stores)
        ? Object.fromEntries(stores.map((n) => [n, tx.objectStore(n)]))
        : tx.objectStore(stores);
      const r = fn(s, tx);
      if (r && typeof r === 'object' && 'onsuccess' in r) r.onsuccess = () => { out = r.result; };
    } catch (err) {
      try { tx.abort(); } catch (_) { /* already finished */ }
      reject(err);
    }
  });
}

/** Replace the whole dataset in one transaction (restore, undo). */
export async function replaceAll(data) {
  return write(STORES, (s) => {
    STORES.forEach((n) => s[n].clear());
    (data.accounts || []).forEach((a) => s.accounts.put(a));
    (data.categories || []).forEach((c) => s.categories.put(c));
    (data.entries || []).forEach((e) => s.entries.put(e));
    (data.settings || []).forEach((x) => s.settings.put(x));
  });
}

export async function clearAll() {
  return write(STORES, (s) => { STORES.forEach((n) => s[n].clear()); });
}
