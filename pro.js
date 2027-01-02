/**
 * FX Journal v4 Pro Engines
 *  - Live Bangladesh Time (BST, UTC+6) Forex Session Clock
 *  - Auto Lot Size Calculator
 *  - Monthly P&L Calendar & Streaks / Best-Worst Stats
 *  - 4-Digit PIN hashing
 *  - Screenshot -> Trades Auto-Import (Free Gemini AI Vision + Lazy-loaded Tesseract.js OCR + MT4/MT5 CSV Parser)
 */
(function (global) {
  // ---- 1. Live Forex Session Clock (Bangladesh Standard Time = UTC+6) ----
  function getLiveSessionsBST() {
    const now = new Date();
    const utcMinutes = now.getUTCHours() * 60 + now.getUTCMinutes();
    const bstDate = new Date(now.getTime() + 6 * 3600 * 1000);
    const pad = (n) => String(n).padStart(2, '0');
    const hh = bstDate.getUTCHours();
    const mm = bstDate.getUTCMinutes();
    const ampm = hh >= 12 ? 'PM' : 'AM';
    const h12 = hh % 12 || 12;
    const timeStr = `${h12}:${pad(mm)} ${ampm} BST`;

    // Standard Forex UTC session windows:
    // Asian (Tokyo): 00:00 - 09:00 UTC (06:00 - 15:00 BST)
    // London:        08:00 - 17:00 UTC (14:00 - 23:00 BST)
    // New York:      13:00 - 22:00 UTC (19:00 - 04:00 BST)
    const isWeekday = now.getUTCDay() !== 0 && now.getUTCDay() !== 6;
    const asian = isWeekday && utcMinutes >= 0 && utcMinutes < 540;
    const london = isWeekday && utcMinutes >= 480 && utcMinutes < 1020;
    const ny = isWeekday && utcMinutes >= 780 && utcMinutes < 1320;
    const overlap = london && ny;

    return {
      timeStr,
      sessions: [
        { name: 'Asian', hours: '6AM–3PM', open: asian },
        { name: 'London', hours: '2PM–11PM', open: london },
        { name: 'New York', hours: '7PM–4AM', open: ny },
        { name: 'Overlap', hours: '7PM–11PM', open: overlap }
      ]
    };
  }

  // ---- 2. Auto Lot Size Calculator ----
  function calculateLotSize({ balance, riskPct, slPips, pair }) {
    const bal = Number(balance) || 0;
    const rPct = Number(riskPct) || 0;
    const sl = Number(slPips) || 0;
    if (bal <= 0 || rPct <= 0 || sl <= 0) {
      return { lot: 0, riskAmount: 0, pipValue: 0 };
    }

    const p = (pair || 'EURUSD').toUpperCase().trim();
    const riskAmount = bal * (rPct / 100);
    // Approximate pip value per 1.00 standard lot (USD quote)
    let pipValuePerStdLot = 10;
    if (p.includes('JPY')) pipValuePerStdLot = 6.5;
    else if (p.startsWith('XAU') || p.includes('GOLD')) pipValuePerStdLot = 10;
    else if (p.startsWith('BTC') || p.startsWith('ETH')) pipValuePerStdLot = 1;
    else if (p.endsWith('CAD')) pipValuePerStdLot = 7.3;
    else if (p.endsWith('CHF')) pipValuePerStdLot = 11.2;

    const rawLot = riskAmount / (sl * pipValuePerStdLot);
    const lot = Math.max(0.01, Math.floor(rawLot * 100) / 100);
    const pipValue = lot * pipValuePerStdLot;

    return {
      lot: Math.round(lot * 100) / 100,
      riskAmount: Math.round(riskAmount * 100) / 100,
      pipValue: Math.round(pipValue * 100) / 100
    };
  }

  // ---- 3. Streaks & Best/Worst Trade Stats ----
  function computeStreaksAndExtremes(trades) {
    const closed = [...trades]
      .filter((tr) => tr.result !== 'OPEN')
      .sort((a, b) => new Date(a.date || 0) - new Date(b.date || 0));

    let bestWinStreak = 0;
    let curWin = 0;
    let curLoss = 0;
    let bestLossStreak = 0;
    let bestTrade = null;
    let worstTrade = null;

    closed.forEach((tr) => {
      const pnl = Number(tr.pnl) || 0;
      if (tr.result === 'WIN') {
        curWin++;
        curLoss = 0;
        if (curWin > bestWinStreak) bestWinStreak = curWin;
      } else if (tr.result === 'LOSS') {
        curLoss++;
        curWin = 0;
        if (curLoss > bestLossStreak) bestLossStreak = curLoss;
      } else {
        curWin = 0;
        curLoss = 0;
      }
      if (!bestTrade || pnl > (Number(bestTrade.pnl) || 0)) bestTrade = tr;
      if (!worstTrade || pnl < (Number(worstTrade.pnl) || 0)) worstTrade = tr;
    });

    return {
      bestWinStreak,
      bestLossStreak,
      bestTrade,
      worstTrade
    };
  }

  // ---- 4. Monthly P&L Calendar Map ----
  function buildMonthCalendar(trades, year, monthZeroIndexed) {
    const byDay = new Map();
    trades.forEach((tr) => {
      if (!tr.date || tr.result === 'OPEN') return;
      const d = new Date(tr.date);
      if (isNaN(d.getTime())) return;
      if (d.getFullYear() !== year || d.getMonth() !== monthZeroIndexed) return;
      const day = d.getDate();
      if (!byDay.has(day)) byDay.set(day, { day, pnl: 0, count: 0, wins: 0, losses: 0 });
      const entry = byDay.get(day);
      entry.pnl += Number(tr.pnl) || 0;
      entry.count++;
      if (tr.result === 'WIN') entry.wins++;
      if (tr.result === 'LOSS') entry.losses++;
    });

    const firstWeekday = new Date(year, monthZeroIndexed, 1).getDay();
    const daysInMonth = new Date(year, monthZeroIndexed + 1, 0).getDate();
    return { firstWeekday, daysInMonth, byDay };
  }

  // ---- 5. PIN Hash Helper ----
  async function hashPin(pin) {
    const str = `fxj_salt_v4_${String(pin || '')}`;
    if (global.crypto && global.crypto.subtle) {
      const buf = new TextEncoder().encode(str);
      const digest = await global.crypto.subtle.digest('SHA-256', buf);
      return Array.from(new Uint8Array(digest)).map((b) => b.toString(16).padStart(2, '0')).join('');
    }
    let h = 2166136261;
    for (let i = 0; i < str.length; i++) {
      h ^= str.charCodeAt(i);
      h = Math.imul(h, 16777619);
    }
    return `fnv_${(h >>> 0).toString(16)}`;
  }

  // ---- 6. Screenshot Auto-Import: Gemini AI Vision ----
  function fileToBase64(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const res = String(reader.result || '');
        const idx = res.indexOf(',');
        resolve(idx >= 0 ? res.slice(idx + 1) : res);
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  async function scanWithGeminiAI(file, apiKey) {
    const base64 = await fileToBase64(file);
    const mimeType = file.type || 'image/jpeg';
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${encodeURIComponent(apiKey)}`;

    const prompt = `Extract all closed forex/gold/crypto trades visible in this trading history screenshot (MT4, MT5, cTrader, or TradingView).
Return ONLY a valid JSON array (no markdown fences, no commentary). Each object must use these exact keys:
{
  "pair": "EURUSD or XAUUSD (uppercase, no slash)",
  "direction": "BUY or SELL",
  "lotSize": number or "",
  "entryPrice": number or "",
  "exitPrice": number or "",
  "pnl": number (negative for loss, positive for profit),
  "date": "YYYY-MM-DDTHH:MM" (if missing use today's date),
  "notes": "short note or empty string"
}
If no trades are visible, return [].`;

    const res = await fetch(endpoint, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        contents: [{
          parts: [
            { text: prompt },
            { inline_data: { mime_type: mimeType, data: base64 } }
          ]
        }]
      })
    });

    if (!res.ok) {
      throw new Error(`Gemini API HTTP ${res.status}`);
    }
    const json = await res.json();
    const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '[]';
    const cleaned = rawText.replace(/```json/gi, '').replace(/```/g, '').trim();
    const match = cleaned.match(/\[[\s\S]*\]/);
    const arr = JSON.parse(match ? match[0] : cleaned);
    if (!Array.isArray(arr)) return [];

    return normalizeParsedTrades(arr);
  }

  // ---- 7. Screenshot Auto-Import: Offline OCR (Tesseract.js lazy load) ----
  function loadTesseractScript() {
    if (global.Tesseract) return Promise.resolve(global.Tesseract);
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';
      s.async = true;
      s.onload = () => resolve(global.Tesseract);
      s.onerror = () => reject(new Error('Could not load OCR engine (check internet for first download)'));
      document.head.appendChild(s);
    });
  }

  async function scanWithOfflineOCR(file) {
    const Tesseract = await loadTesseractScript();
    const { data } = await Tesseract.recognize(file, 'eng');
    const text = data && data.text ? data.text : '';
    return parseTradesFromOCRText(text);
  }

  function parseTradesFromOCRText(text) {
    const lines = String(text || '').split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    const results = [];
    const today = new Date().toISOString().slice(0, 16);
    const pairRe = /\b(EURUSD|GBPUSD|USDJPY|XAUUSD|GBPJPY|AUDUSD|USDCAD|USDCHF|NZDUSD|EURJPY|EURGBP|AUDJPY|CADJPY|BTCUSD|ETHUSD|US30|NAS100|GER40)\b/i;

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      const pm = line.match(pairRe);
      if (!pm) continue;
      const chunk = `${line} ${lines[i + 1] || ''}`;
      const dm = chunk.match(/\b(buy|sell)\b/i);
      const lotM = chunk.match(/\b(0\.\d{1,2}|[1-9]\d?\.\d{1,2})\b/);
      // Last signed or decimal number is typically profit/loss in MT4/MT5 rows
      const nums = chunk.match(/[-+]?\d+(?:\.\d{1,2})/g) || [];
      const pnlCandidate = nums.length ? parseFloat(nums[nums.length - 1]) : 0;

      results.push({
        pair: pm[1].toUpperCase(),
        direction: dm ? dm[1].toUpperCase() : 'BUY',
        lotSize: lotM ? parseFloat(lotM[1]) : '',
        entryPrice: '',
        exitPrice: '',
        pnl: isNaN(pnlCandidate) ? 0 : pnlCandidate,
        date: today,
        notes: 'OCR Import'
      });
    }
    return normalizeParsedTrades(results);
  }

  // ---- 8. MT4/MT5 CSV Parser ----
  function parseCSVTrades(csvText) {
    const lines = String(csvText || '').split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    if (lines.length < 2) return [];
    const delim = lines[0].includes(';') ? ';' : lines[0].includes('\t') ? '\t' : ',';
    const splitRow = (row) => row.split(delim).map((c) => c.replace(/^"|"$/g, '').trim());
    const headers = splitRow(lines[0]).map((h) => h.toLowerCase());

    const findCol = (keys) => headers.findIndex((h) => keys.some((k) => h.includes(k)));
    const iPair = findCol(['pair', 'symbol', 'item', 'instrument']);
    const iDir = findCol(['dir', 'type', 'side', 'action']);
    const iLot = findCol(['lot', 'volume', 'size']);
    const iEntry = findCol(['open price', 'entry', 'open']);
    const iExit = findCol(['close price', 'exit', 'close']);
    const iPnl = findCol(['profit', 'pnl', 'p&l', 'net']);
    const iDate = findCol(['date', 'time', 'opened']);
    const iNotes = findCol(['note', 'comment']);

    const out = [];
    for (let r = 1; r < lines.length; r++) {
      const cols = splitRow(lines[r]);
      const pair = iPair >= 0 ? (cols[iPair] || '').toUpperCase().replace(/[^A-Z0-9]/g, '') : '';
      if (!pair) continue;
      const rawDir = iDir >= 0 ? (cols[iDir] || '').toUpperCase() : 'BUY';
      const direction = rawDir.includes('SELL') || rawDir.includes('SHORT') ? 'SELL' : 'BUY';
      const pnl = iPnl >= 0 ? parseFloat(String(cols[iPnl]).replace(/[^-0-9.]/g, '')) || 0 : 0;
      const lotSize = iLot >= 0 ? parseFloat(String(cols[iLot]).replace(/[^0-9.]/g, '')) : '';
      const entryPrice = iEntry >= 0 ? parseFloat(String(cols[iEntry]).replace(/[^0-9.]/g, '')) : '';
      const exitPrice = iExit >= 0 ? parseFloat(String(cols[iExit]).replace(/[^0-9.]/g, '')) : '';
      const dateRaw = iDate >= 0 ? cols[iDate] : '';
      const d = dateRaw ? new Date(dateRaw.replace(/\./g, '-')) : new Date();
      const date = isNaN(d.getTime()) ? new Date().toISOString().slice(0, 16) : d.toISOString().slice(0, 16);

      out.push({
        pair,
        direction,
        lotSize: isNaN(lotSize) ? '' : lotSize,
        entryPrice: isNaN(entryPrice) ? '' : entryPrice,
        exitPrice: isNaN(exitPrice) ? '' : exitPrice,
        pnl,
        date,
        notes: iNotes >= 0 ? (cols[iNotes] || '') : 'CSV Import'
      });
    }
    return normalizeParsedTrades(out);
  }

  function normalizeParsedTrades(arr) {
    const today = new Date().toISOString().slice(0, 16);
    return arr
      .filter((t) => t && t.pair)
      .map((t) => {
        const pnl = Number(t.pnl) || 0;
        return {
          pair: String(t.pair).toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 12),
          direction: String(t.direction || 'BUY').toUpperCase().includes('SELL') ? 'SELL' : 'BUY',
          lotSize: t.lotSize === '' || isNaN(Number(t.lotSize)) ? '' : Number(t.lotSize),
          entryPrice: t.entryPrice === '' || isNaN(Number(t.entryPrice)) ? '' : Number(t.entryPrice),
          exitPrice: t.exitPrice === '' || isNaN(Number(t.exitPrice)) ? '' : Number(t.exitPrice),
          pnl,
          result: pnl > 0 ? 'WIN' : pnl < 0 ? 'LOSS' : 'BE',
          date: t.date && String(t.date).length >= 10 ? String(t.date).slice(0, 16) : today,
          notes: String(t.notes || '').slice(0, 200)
        };
      });
  }

  global.FXPRO = {
    getLiveSessionsBST,
    calculateLotSize,
    computeStreaksAndExtremes,
    buildMonthCalendar,
    hashPin,
    scanWithGeminiAI,
    scanWithOfflineOCR,
    parseCSVTrades
  };
})(window);
