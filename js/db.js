// Opslag op het toestel (IndexedDB).
// Store "trips": de ritten (sleutel = id). Store "kv": instellingen, vaste locaties, laatste export.

const DB_NAME = 'rittenregistratie';
const DB_VERSION = 1;
let dbPromise = null;

function openDb() {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      if (!('indexedDB' in window)) {
        reject(new Error('Deze browser ondersteunt geen lokale opslag (IndexedDB).'));
        return;
      }
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains('trips')) db.createObjectStore('trips', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
      };
      req.onsuccess = () => {
        const db = req.result;
        db.onversionchange = () => db.close();
        resolve(db);
      };
      req.onerror = () => reject(req.error);
      req.onblocked = () => reject(new Error('De opslag is geblokkeerd door een ander venster van deze app.'));
    });
    dbPromise.catch(() => {
      dbPromise = null;
    });
  }
  return dbPromise;
}

function run(storeName, mode, fn) {
  return openDb().then(
    (db) =>
      new Promise((resolve, reject) => {
        const tx = db.transaction(storeName, mode);
        const req = fn(tx.objectStore(storeName));
        let result;
        if (req) req.onsuccess = () => (result = req.result);
        tx.oncomplete = () => resolve(result);
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error || new Error('Opslaan is afgebroken.'));
      })
  );
}

export const getAllTrips = () => run('trips', 'readonly', (s) => s.getAll()).then((r) => r || []);
export const putTrip = (trip) => run('trips', 'readwrite', (s) => s.put(trip));
export const putTrips = (trips) =>
  run('trips', 'readwrite', (s) => {
    for (const t of trips) s.put(t);
  });
export const deleteTrip = (id) => run('trips', 'readwrite', (s) => s.delete(id));
export const clearTrips = () => run('trips', 'readwrite', (s) => s.clear());
export const getKV = (key) => run('kv', 'readonly', (s) => s.get(key));
export const setKV = (key, value) => run('kv', 'readwrite', (s) => s.put(value, key));
