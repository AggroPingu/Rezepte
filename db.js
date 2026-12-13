// Speicher auf dem iPhone (IndexedDB): Rezepte, Fotos, Einstellungen.

const DB_NAME = "rezepte";
let dbPromise;

function open() {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        db.createObjectStore("kv");      // Rezepte-Liste, Hinweise, Datum
        db.createObjectStore("photos");  // Schlüssel: Rezept-ID → { full: Blob, thumb: Blob }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbPromise;
}

async function run(store, mode, fn) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(store, mode);
    const req = fn(tx.objectStore(store));
    tx.oncomplete = () => resolve(req?.result);
    tx.onerror = () => reject(tx.error);
  });
}

export const getKV = (key) => run("kv", "readonly", (s) => s.get(key));
export const setKV = (key, value) => run("kv", "readwrite", (s) => s.put(value, key));
export const delKV = (key) => run("kv", "readwrite", (s) => s.delete(key));
export const getPhoto = (id) => run("photos", "readonly", (s) => s.get(id));
export const setPhoto = (id, value) => run("photos", "readwrite", (s) => s.put(value, id));
export const deletePhoto = (id) => run("photos", "readwrite", (s) => s.delete(id));
export const photoKeys = () => run("photos", "readonly", (s) => s.getAllKeys());

export async function clearAll() {
  await run("kv", "readwrite", (s) => s.clear());
  await run("photos", "readwrite", (s) => s.clear());
}
