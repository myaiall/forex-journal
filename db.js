/**
 * Offline-first IndexedDB storage layer with automatic localStorage fallback.
 * Stores all Forex trades (including optional compressed chart screenshots) and app settings.
 */
(function (global) {
  const DB_NAME = 'fx_journal_db';
  const DB_VERSION = 1;
  const STORE_TRADES = 'trades';
  const STORE_META = 'meta';
  const LS_TRADES_KEY = 'fx_journal_trades_v1';
  const LS_SETTINGS_KEY = 'fx_journal_settings_v1';

  const DEFAULT_SETTINGS = {
    startingBalance: 1000,
    currency: '$',
    lang: 'bn', // Bengali default with easy switch to EN
    theme: 'dark',
    syncUrl: '',
    autoSync: false,
    lastBackupAt: null,
    lastSyncAt: null,
    seededSample: false
  };

  let dbPromise = null;
  let useFallback = false;

  function openDB() {
    if (useFallback) return Promise.resolve(null);
    if (dbPromise) return dbPromise;

    dbPromise = new Promise((resolve) => {
      if (!('indexedDB' in global)) {
        useFallback = true;
        resolve(null);
        return;
      }
      try {
        const req = indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = (e) => {
          const db = e.target.result;
          if (!db.objectStoreNames.contains(STORE_TRADES)) {
            const store = db.createObjectStore(STORE_TRADES, { keyPath: 'id' });
            store.createIndex('date', 'date', { unique: false });
          }
          if (!db.objectStoreNames.contains(STORE_META)) {
            db.createObjectStore(STORE_META, { keyPath: 'key' });
          }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => {
          useFallback = true;
          resolve(null);
        };
      } catch (_err) {
        useFallback = true;
        resolve(null);
      }
    });

    return dbPromise;
  }

  function lsReadTrades() {
    try {
      const raw = localStorage.getItem(LS_TRADES_KEY);
      return raw ? JSON.parse(raw) : [];
    } catch (_e) {
      return [];
    }
  }

  function lsWriteTrades(trades) {
    try {
      localStorage.setItem(LS_TRADES_KEY, JSON.stringify(trades));
    } catch (_e) {
      // ignore quota errors
    }
  }

  function lsReadSettings() {
    try {
      const raw = localStorage.getItem(LS_SETTINGS_KEY);
      return Object.assign({}, DEFAULT_SETTINGS, raw ? JSON.parse(raw) : {});
    } catch (_e) {
      return Object.assign({}, DEFAULT_SETTINGS);
    }
  }

  function lsWriteSettings(settings) {
    try {
      localStorage.setItem(LS_SETTINGS_KEY, JSON.stringify(settings));
    } catch (_e) {
      // ignore
    }
  }

  async function getAllTrades() {
    const db = await openDB();
    if (!db) return lsReadTrades();

    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_TRADES, 'readonly');
        const req = tx.objectStore(STORE_TRADES).getAll();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => resolve(lsReadTrades());
      } catch (_e) {
        resolve(lsReadTrades());
      }
    });
  }

  async function saveTrade(trade) {
    const db = await openDB();
    if (!db) {
      const list = lsReadTrades();
      const idx = list.findIndex((t) => t.id === trade.id);
      if (idx >= 0) list[idx] = trade;
      else list.push(trade);
      lsWriteTrades(list);
      return trade;
    }

    return new Promise((resolve, reject) => {
      try {
        const tx = db.transaction(STORE_TRADES, 'readwrite');
        tx.objectStore(STORE_TRADES).put(trade);
        tx.oncomplete = () => resolve(trade);
        tx.onerror = (e) => reject(e.target.error);
      } catch (e) {
        reject(e);
      }
    });
  }

  async function saveTradesBulk(trades) {
    const db = await openDB();
    if (!db) {
      const existing = lsReadTrades();
      const map = new Map(existing.map((t) => [t.id, t]));
      trades.forEach((t) => {
        if (t && t.id) map.set(t.id, t);
      });
      lsWriteTrades(Array.from(map.values()));
      return trades.length;
    }

    return new Promise((resolve, reject) => {
      try {
        const tx = db.transaction(STORE_TRADES, 'readwrite');
        const store = tx.objectStore(STORE_TRADES);
        trades.forEach((t) => {
          if (t && t.id) store.put(t);
        });
        tx.oncomplete = () => resolve(trades.length);
        tx.onerror = (e) => reject(e.target.error);
      } catch (e) {
        reject(e);
      }
    });
  }

  async function replaceAllTrades(trades) {
    const db = await openDB();
    if (!db) {
      lsWriteTrades(trades);
      return;
    }

    return new Promise((resolve, reject) => {
      try {
        const tx = db.transaction(STORE_TRADES, 'readwrite');
        const store = tx.objectStore(STORE_TRADES);
        store.clear();
        trades.forEach((t) => {
          if (t && t.id) store.put(t);
        });
        tx.oncomplete = () => resolve();
        tx.onerror = (e) => reject(e.target.error);
      } catch (e) {
        reject(e);
      }
    });
  }

  async function deleteTrade(id) {
    const db = await openDB();
    if (!db) {
      const list = lsReadTrades().filter((t) => t.id !== id);
      lsWriteTrades(list);
      return;
    }

    return new Promise((resolve, reject) => {
      try {
        const tx = db.transaction(STORE_TRADES, 'readwrite');
        tx.objectStore(STORE_TRADES).delete(id);
        tx.oncomplete = () => resolve();
        tx.onerror = (e) => reject(e.target.error);
      } catch (e) {
        reject(e);
      }
    });
  }

  async function getSettings() {
    const db = await openDB();
    if (!db) return lsReadSettings();

    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_META, 'readonly');
        const req = tx.objectStore(STORE_META).get('settings');
        req.onsuccess = () => {
          const val = req.result ? req.result.value : null;
          resolve(Object.assign({}, DEFAULT_SETTINGS, val || {}));
        };
        req.onerror = () => resolve(lsReadSettings());
      } catch (_e) {
        resolve(lsReadSettings());
      }
    });
  }

  async function saveSettings(settings) {
    const merged = Object.assign({}, DEFAULT_SETTINGS, settings);
    lsWriteSettings(merged);
    const db = await openDB();
    if (!db) return merged;

    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_META, 'readwrite');
        tx.objectStore(STORE_META).put({ key: 'settings', value: merged });
        tx.oncomplete = () => resolve(merged);
        tx.onerror = () => resolve(merged);
      } catch (_e) {
        resolve(merged);
      }
    });
  }

  async function clearAllData() {
    try {
      localStorage.removeItem(LS_TRADES_KEY);
      localStorage.removeItem(LS_SETTINGS_KEY);
    } catch (_e) {
      // ignore
    }
    const db = await openDB();
    if (!db) return;

    return new Promise((resolve) => {
      try {
        const tx = db.transaction([STORE_TRADES, STORE_META], 'readwrite');
        tx.objectStore(STORE_TRADES).clear();
        tx.objectStore(STORE_META).clear();
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      } catch (_e) {
        resolve();
      }
    });
  }

  global.FXDB = {
    DEFAULT_SETTINGS,
    getAllTrades,
    saveTrade,
    saveTradesBulk,
    replaceAllTrades,
    deleteTrade,
    getSettings,
    saveSettings,
    clearAllData
  };
})(window);
