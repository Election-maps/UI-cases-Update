/**
 * Lightweight IndexedDB persistence with localStorage fallback.
 * Handles large Excel datasets (thousands of rows) safely offline.
 */
const CasesDB = (() => {
  const DB_NAME = "ui_cases_update_db";
  const DB_VERSION = 1;
  const STORE_NAME = "workspace";
  const STATE_KEY = "active_dataset";
  const FALLBACK_KEY = "ui_cases_update_fallback_v1";

  function openDB() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) {
        reject(new Error("IndexedDB unavailable"));
        return;
      }
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function save(payload) {
    try {
      const db = await openDB();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, "readwrite");
        tx.objectStore(STORE_NAME).put(payload, STATE_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
      db.close();
      return true;
    } catch {
      try {
        localStorage.setItem(FALLBACK_KEY, JSON.stringify(payload));
        return true;
      } catch {
        return false;
      }
    }
  }

  async function load() {
    try {
      const db = await openDB();
      const data = await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, "readonly");
        const req = tx.objectStore(STORE_NAME).get(STATE_KEY);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => reject(req.error);
      });
      db.close();
      if (data) return data;
    } catch {
      // Fall through to localStorage
    }
    try {
      const raw = localStorage.getItem(FALLBACK_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  async function clear() {
    try {
      const db = await openDB();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, "readwrite");
        tx.objectStore(STORE_NAME).delete(STATE_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
      db.close();
    } catch {
      // Ignore
    }
    try {
      localStorage.removeItem(FALLBACK_KEY);
    } catch {
      // Ignore
    }
  }

  return { save, load, clear };
})();
