/**
 * Offline-first IndexedDB storage layer (v2) with automatic localStorage fallback.
 * Safely upgrades v1 databases WITHOUT losing any existing trades or settings.
 * Stores:
 *  - trades: Forex trade logs (with media ID references + legacy screenshot support)
 *  - meta:   settings, funds (deposits/withdrawals), customSections, customCategories
 *  - media:  binary Blobs / data URLs for multiple images, voice notes, videos, and wallpaper
 */
(function (global) {
  const DB_NAME = 'fx_journal_db';
  const DB_VERSION = 2;
  const STORE_TRADES = 'trades';
  const STORE_META = 'meta';
  const STORE_MEDIA = 'media';

  const LS_TRADES_KEY = 'fx_journal_trades_v1';
  const LS_SETTINGS_KEY = 'fx_journal_settings_v1';
  const LS_FUNDS_KEY = 'fx_journal_funds_v2';
  const LS_SECTIONS_KEY = 'fx_journal_sections_v2';
  const LS_CATEGORIES_KEY = 'fx_journal_categories_v2';
  const LS_ACCOUNTS_KEY = 'fx_journal_accounts_v4';

  const DEFAULT_ACCOUNTS = [
    {
      id: 'acc_default',
      name: 'Main Account',
      type: 'Real', // Real | Demo | Prop Firm
      startingBalance: 1000,
      currency: '$',
      dailyMaxLoss: 0,
      maxTradesPerDay: 0,
      profitTargetPct: 0,
      maxDailyDDPct: 0,
      maxOverallDDPct: 0
    }
  ];

  const DEFAULT_SETTINGS = {
    startingBalance: 1000,
    currency: '$',
    activeAccountId: 'acc_default',
    hideBalances: false,
    pinHash: '',
    geminiApiKey: '',
    lang: 'bn',
    theme: 'dark',
    syncUrl: '',
    autoSync: true,
    syncPending: false,
    syncMediaToDrive: true,
    lastBackupAt: null,
    lastSyncAt: null,
    seededSample: false,
    // Full background & color customization
    customTheme: {
      enabled: false,
      bg: '#0b1117',
      surface: '#15202b',
      accent: '#38bdf8',
      text: '#f1f5f9',
      wallpaperMediaId: null,
      wallpaperOverlay: 0.65,
      wallpaperBlur: 0
    }
  };

  const DEFAULT_CATEGORIES = {
    pairs: ['EURUSD', 'GBPUSD', 'USDJPY', 'XAUUSD', 'GBPJPY', 'AUDUSD', 'USDCAD', 'BTCUSD'],
    sessions: ['London', 'New York', 'Overlap', 'Asian'],
    strategies: ['Order Block', 'Breakout', 'Pullback', 'Liquidity Sweep', 'Support/Resistance', 'Trendline', 'News Trade'],
    emotions: ['Disciplined', 'Confident', 'Hesitant', 'FOMO', 'Revenge', 'Greedy'],
    tags: ['A+ Setup', 'Scalp', 'Swing', 'Intraday', 'News']
  };

  const DEFAULT_SECTIONS = [
    {
      id: 'sec_rules',
      title: 'ট্রেডিং রুলস (Trading Rules)',
      items: [
        { id: 'r1', text: 'প্রতি ট্রেডে সর্বোচ্চ 1%-2% রিস্ক নেবো।', done: false },
        { id: 'r2', text: 'কনফার্মেশন ছাড়া এন্ট্রি নেবো না।', done: false }
      ]
    }
  ];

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

      let settled = false;
      const done = (val) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        resolve(val);
      };

      const timer = setTimeout(() => {
        useFallback = true;
        done(null);
      }, 2000);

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
          if (!db.objectStoreNames.contains(STORE_MEDIA)) {
            db.createObjectStore(STORE_MEDIA, { keyPath: 'id' });
          }
        };
        req.onblocked = () => {
          useFallback = true;
          done(null);
        };
        req.onsuccess = () => {
          const db = req.result;
          db.onversionchange = () => {
            try { db.close(); } catch (_e) {}
          };
          done(db);
        };
        req.onerror = () => {
          useFallback = true;
          done(null);
        };
      } catch (_err) {
        useFallback = true;
        done(null);
      }
    });

    return dbPromise;
  }

  function lsRead(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch (_e) {
      return fallback;
    }
  }

  function lsWrite(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
    } catch (_e) {
      // ignore quota errors
    }
  }

  async function metaGet(key, lsKey, fallback) {
    const db = await openDB();
    if (!db) return lsRead(lsKey, fallback);

    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_META, 'readonly');
        const req = tx.objectStore(STORE_META).get(key);
        req.onsuccess = () => {
          resolve(req.result && req.result.value !== undefined ? req.result.value : fallback);
        };
        req.onerror = () => resolve(lsRead(lsKey, fallback));
      } catch (_e) {
        resolve(lsRead(lsKey, fallback));
      }
    });
  }

  async function metaSet(key, lsKey, value) {
    lsWrite(lsKey, value);
    const db = await openDB();
    if (!db) return value;

    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_META, 'readwrite');
        tx.objectStore(STORE_META).put({ key, value });
        tx.oncomplete = () => resolve(value);
        tx.onerror = () => resolve(value);
      } catch (_e) {
        resolve(value);
      }
    });
  }

  // Trades
  async function getAllTrades() {
    const db = await openDB();
    if (!db) return lsRead(LS_TRADES_KEY, []);

    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_TRADES, 'readonly');
        const req = tx.objectStore(STORE_TRADES).getAll();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => resolve(lsRead(LS_TRADES_KEY, []));
      } catch (_e) {
        resolve(lsRead(LS_TRADES_KEY, []));
      }
    });
  }

  async function saveTrade(trade) {
    const db = await openDB();
    if (!db) {
      const list = lsRead(LS_TRADES_KEY, []);
      const idx = list.findIndex((t) => t.id === trade.id);
      if (idx >= 0) list[idx] = trade;
      else list.push(trade);
      lsWrite(LS_TRADES_KEY, list);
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
      const existing = lsRead(LS_TRADES_KEY, []);
      const map = new Map(existing.map((t) => [t.id, t]));
      trades.forEach((t) => {
        if (t && t.id) map.set(t.id, t);
      });
      lsWrite(LS_TRADES_KEY, Array.from(map.values()));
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

  async function deleteTrade(id) {
    const db = await openDB();
    if (!db) {
      lsWrite(LS_TRADES_KEY, lsRead(LS_TRADES_KEY, []).filter((t) => t.id !== id));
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

  // Settings
  async function getSettings() {
    const raw = await metaGet('settings', LS_SETTINGS_KEY, {});
    const merged = Object.assign({}, DEFAULT_SETTINGS, raw || {});
    merged.customTheme = Object.assign({}, DEFAULT_SETTINGS.customTheme, (raw && raw.customTheme) || {});
    return merged;
  }

  async function saveSettings(settings) {
    const merged = Object.assign({}, DEFAULT_SETTINGS, settings || {});
    merged.customTheme = Object.assign({}, DEFAULT_SETTINGS.customTheme, (settings && settings.customTheme) || {});
    return metaSet('settings', LS_SETTINGS_KEY, merged);
  }

  // Funds (Deposits & Withdrawals)
  async function getFunds() {
    const list = await metaGet('funds', LS_FUNDS_KEY, []);
    return Array.isArray(list) ? list : [];
  }

  async function saveFunds(funds) {
    return metaSet('funds', LS_FUNDS_KEY, Array.isArray(funds) ? funds : []);
  }

  // Custom Categories
  async function getCustomCategories() {
    const raw = await metaGet('customCategories', LS_CATEGORIES_KEY, null);
    if (!raw || typeof raw !== 'object') {
      return JSON.parse(JSON.stringify(DEFAULT_CATEGORIES));
    }
    return {
      pairs: Array.isArray(raw.pairs) ? raw.pairs : [...DEFAULT_CATEGORIES.pairs],
      sessions: Array.isArray(raw.sessions) ? raw.sessions : [...DEFAULT_CATEGORIES.sessions],
      strategies: Array.isArray(raw.strategies) ? raw.strategies : [...DEFAULT_CATEGORIES.strategies],
      emotions: Array.isArray(raw.emotions) ? raw.emotions : [...DEFAULT_CATEGORIES.emotions],
      tags: Array.isArray(raw.tags) ? raw.tags : [...DEFAULT_CATEGORIES.tags]
    };
  }

  async function saveCustomCategories(cats) {
    return metaSet('customCategories', LS_CATEGORIES_KEY, cats);
  }

  // Custom Sections
  async function getCustomSections() {
    const raw = await metaGet('customSections', LS_SECTIONS_KEY, null);
    return Array.isArray(raw) ? raw : JSON.parse(JSON.stringify(DEFAULT_SECTIONS));
  }

  async function saveCustomSections(sections) {
    return metaSet('customSections', LS_SECTIONS_KEY, Array.isArray(sections) ? sections : []);
  }

  // Binary Media Store (images, voice notes, videos, wallpaper)
  async function saveMedia(record) {
    const db = await openDB();
    if (!db) {
      throw new Error('IndexedDB unavailable for media');
    }
    return new Promise((resolve, reject) => {
      try {
        const tx = db.transaction(STORE_MEDIA, 'readwrite');
        tx.objectStore(STORE_MEDIA).put(record);
        tx.oncomplete = () => resolve(record);
        tx.onerror = (e) => reject(e.target.error);
      } catch (e) {
        reject(e);
      }
    });
  }

  async function getMedia(id) {
    if (!id) return null;
    const db = await openDB();
    if (!db) return null;
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_MEDIA, 'readonly');
        const req = tx.objectStore(STORE_MEDIA).get(id);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      } catch (_e) {
        resolve(null);
      }
    });
  }

  async function getAllMediaIds() {
    const db = await openDB();
    if (!db) return [];
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_MEDIA, 'readonly');
        const req = tx.objectStore(STORE_MEDIA).getAllKeys();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => resolve([]);
      } catch (_e) {
        resolve([]);
      }
    });
  }

  async function deleteMedia(id) {
    if (!id) return;
    const db = await openDB();
    if (!db) return;
    return new Promise((resolve) => {
      try {
        const tx = db.transaction(STORE_MEDIA, 'readwrite');
        tx.objectStore(STORE_MEDIA).delete(id);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      } catch (_e) {
        resolve();
      }
    });
  }

  async function clearAllData() {
    [LS_TRADES_KEY, LS_SETTINGS_KEY, LS_FUNDS_KEY, LS_SECTIONS_KEY, LS_CATEGORIES_KEY].forEach((k) => {
      try { localStorage.removeItem(k); } catch (_e) {}
    });
    const db = await openDB();
    if (!db) return;
    return new Promise((resolve) => {
      try {
        const tx = db.transaction([STORE_TRADES, STORE_META, STORE_MEDIA], 'readwrite');
        tx.objectStore(STORE_TRADES).clear();
        tx.objectStore(STORE_META).clear();
        tx.objectStore(STORE_MEDIA).clear();
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      } catch (_e) {
        resolve();
      }
    });
  }

  // Multi-Accounts (Real / Demo / Prop Firm)
  async function getAccounts() {
    const raw = await metaGet('accounts', LS_ACCOUNTS_KEY, null);
    if (!Array.isArray(raw) || raw.length === 0) {
      return JSON.parse(JSON.stringify(DEFAULT_ACCOUNTS));
    }
    return raw;
  }

  async function saveAccounts(accounts) {
    return metaSet('accounts', LS_ACCOUNTS_KEY, Array.isArray(accounts) && accounts.length ? accounts : JSON.parse(JSON.stringify(DEFAULT_ACCOUNTS)));
  }

  global.FXDB = {
    DEFAULT_SETTINGS,
    DEFAULT_CATEGORIES,
    DEFAULT_SECTIONS,
    DEFAULT_ACCOUNTS,
    getAllTrades,
    saveTrade,
    saveTradesBulk,
    deleteTrade,
    getSettings,
    saveSettings,
    getFunds,
    saveFunds,
    getAccounts,
    saveAccounts,
    getCustomCategories,
    saveCustomCategories,
    getCustomSections,
    saveCustomSections,
    saveMedia,
    getMedia,
    getAllMediaIds,
    deleteMedia,
    clearAllData
  };
})(window);
