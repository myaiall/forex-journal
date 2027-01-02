/**
 * FX Journal v2 — Offline-First Mobile Forex Trading Journal PWA
 * Features:
 *  - Separate Deposits & Withdrawals wallet tracking
 *  - Multiple Images, Live Voice Recording, & Video Recording per trade (IndexedDB Blob store)
 *  - User-created Custom Sections & Custom Categories (Pairs, Sessions, Strategies, Emotions, Tags)
 *  - Full Background, Color & Wallpaper Theme Customizer
 *  - Automatic Background Sync to Google Sheets + Google Drive (with offline queue)
 */
(function () {
  const state = {
    trades: [],
    funds: [],
    customSections: [],
    customCategories: null,
    settings: Object.assign({}, FXDB.DEFAULT_SETTINGS),
    activeView: 'dashboard',
    resultFilter: 'ALL',
    searchQuery: '',
    editingId: null,
    formDirection: 'BUY',
    formResult: 'WIN',
    formFundType: 'deposit',
    // Active form media refs: [{ id, type: 'image'|'audio'|'video', name, mimeType, driveUploaded? }]
    formMedia: [],
    // Transient object URLs for cleanup
    objectUrls: [],
    wallpaperObjectUrl: null,
    // Voice recorder
    mediaRecorder: null,
    recChunks: [],
    recTimer: null,
    recSeconds: 0,
    // Sync debounce
    syncDebounce: null,
    deferredInstallPrompt: null
  };

  const THEME_PRESETS = {
    slate: { enabled: false, theme: 'dark', bg: '#0b1117', surface: '#15202b', accent: '#38bdf8', text: '#f1f5f9' },
    emerald: { enabled: true, theme: 'dark', bg: '#061712', surface: '#0d261e', accent: '#10b981', text: '#ecfdf5' },
    ocean: { enabled: true, theme: 'dark', bg: '#071321', surface: '#10243a', accent: '#38bdf8', text: '#f0f9ff' },
    obsidian: { enabled: true, theme: 'dark', bg: '#000000', surface: '#121212', accent: '#22c55e', text: '#f8fafc' },
    light: { enabled: false, theme: 'light', bg: '#f3f6fa', surface: '#ffffff', accent: '#0284c7', text: '#0f172a' }
  };

  const APPS_SCRIPT_CODE = `const TRADES_SHEET = 'FX_Journal_Trades';
const FUNDS_SHEET = 'FX_Journal_Funds';
const META_SHEET = 'FX_Journal_Meta';
const BACKUP_FOLDER_NAME = 'FX_Journal_Backups';
const MEDIA_FOLDER_NAME = 'FX_Journal_Media';
const BACKUP_JSON_NAME = 'FX_Journal_AutoBackup.json';

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
  }
  return sheet;
}
function getOrCreateFolder(parent, name) {
  const it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}
function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
function readSheetObjects(sheet) {
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  return rows.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}
function writeSheetObjects(sheet, headers, items) {
  sheet.clearContents();
  const data = [headers];
  items.forEach((item) => {
    data.push(headers.map((h) => {
      const v = item[h];
      if (v === undefined || v === null) return '';
      return typeof v === 'object' ? JSON.stringify(v) : v;
    }));
  });
  sheet.getRange(1, 1, data.length, headers.length).setValues(data);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
}
function doGet() {
  try {
    const folder = getOrCreateFolder(null, BACKUP_FOLDER_NAME);
    const files = folder.getFilesByName(BACKUP_JSON_NAME);
    if (files.hasNext()) {
      const parsed = JSON.parse(files.next().getBlob().getDataAsString());
      return jsonResponse({ ok: true, source: 'drive', ...parsed });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    return jsonResponse({
      ok: true,
      source: 'sheets',
      trades: readSheetObjects(getOrCreateSheet(ss, TRADES_SHEET, [])),
      funds: readSheetObjects(getOrCreateSheet(ss, FUNDS_SHEET, []))
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'uploadMedia' && body.base64 && body.filename) {
      const root = getOrCreateFolder(null, BACKUP_FOLDER_NAME);
      const mediaFolder = getOrCreateFolder(root, MEDIA_FOLDER_NAME);
      const blob = Utilities.newBlob(Utilities.base64Decode(body.base64), body.mimeType || 'application/octet-stream', body.filename);
      const existing = mediaFolder.getFilesByName(body.filename);
      if (existing.hasNext()) existing.next().setTrashed(true);
      const file = mediaFolder.createFile(blob);
      return jsonResponse({ ok: true, fileId: file.getId(), url: file.getUrl(), name: file.getName() });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const trades = Array.isArray(body.trades) ? body.trades : [];
    const funds = Array.isArray(body.funds) ? body.funds : [];
    const customCategories = body.customCategories || {};
    const customSections = Array.isArray(body.customSections) ? body.customSections : [];
    const settings = body.settings || {};
    const tradeHeaders = ['id','date','pair','direction','lotSize','entryPrice','stopLoss','takeProfit','exitPrice','result','pnl','pips','rr','session','strategy','emotion','tag','notes','mediaCount','updatedAt'];
    writeSheetObjects(getOrCreateSheet(ss, TRADES_SHEET, tradeHeaders), tradeHeaders, trades);
    const fundHeaders = ['id','date','type','amount','method','note'];
    writeSheetObjects(getOrCreateSheet(ss, FUNDS_SHEET, fundHeaders), fundHeaders, funds);
    const metaSheet = getOrCreateSheet(ss, META_SHEET, ['key','value']);
    metaSheet.clearContents();
    metaSheet.getRange(1, 1, 4, 2).setValues([
      ['key', 'value'],
      ['settings', JSON.stringify(settings)],
      ['customCategories', JSON.stringify(customCategories)],
      ['customSections', JSON.stringify(customSections)]
    ]);
    metaSheet.getRange(1, 1, 1, 2).setFontWeight('bold');
    const folder = getOrCreateFolder(null, BACKUP_FOLDER_NAME);
    const snapshot = JSON.stringify({ version: 2, syncedAt: new Date().toISOString(), settings, customCategories, customSections, funds, trades }, null, 2);
    const existing = folder.getFilesByName(BACKUP_JSON_NAME);
    if (existing.hasNext()) existing.next().setContent(snapshot);
    else folder.createFile(BACKUP_JSON_NAME, snapshot, MimeType.PLAIN_TEXT);
    return jsonResponse({ ok: true, tradesCount: trades.length, fundsCount: funds.length, driveSaved: true });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}`;

  const $ = (id) => document.getElementById(id);

  function t(key) {
    const dict = FXI18N[state.settings.lang] || FXI18N.bn;
    return dict[key] || FXI18N.en[key] || key;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function formatMoney(val, showSign = false) {
    if (state.settings.hideBalances) return '••••••';
    const num = Number(val) || 0;
    const acc = getActiveAccount();
    const cur = (acc && acc.currency) || state.settings.currency || '$';
    const abs = Math.abs(num).toLocaleString(undefined, {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
    if (num < 0) return `-${cur}${abs}`;
    if (showSign && num > 0) return `+${cur}${abs}`;
    return `${cur}${abs}`;
  }

  function getActiveAccount() {
    const id = state.settings.activeAccountId || 'acc_default';
    return state.accounts.find((a) => a.id === id) || state.accounts[0] || FXDB.DEFAULT_ACCOUNTS[0];
  }

  function getAccountTrades() {
    const accId = (getActiveAccount() || {}).id || 'acc_default';
    return state.trades.filter((tr) => (tr.accountId || 'acc_default') === accId);
  }

  function getAccountFunds() {
    const accId = (getActiveAccount() || {}).id || 'acc_default';
    return state.funds.filter((f) => (f.accountId || 'acc_default') === accId);
  }

  function formatDateShort(iso) {
    if (!iso) return '—';
    const d = new Date(iso);
    if (isNaN(d.getTime())) return String(iso).slice(0, 10);
    return d.toLocaleDateString(state.settings.lang === 'bn' ? 'bn-BD' : 'en-US', {
      month: 'short',
      day: 'numeric',
      hour: '2-digit',
      minute: '2-digit'
    });
  }

  function toLocalDateTimeInput(dateObj) {
    const pad = (n) => String(n).padStart(2, '0');
    return `${dateObj.getFullYear()}-${pad(dateObj.getMonth() + 1)}-${pad(dateObj.getDate())}T${pad(dateObj.getHours())}:${pad(dateObj.getMinutes())}`;
  }

  function uid(prefix = 'tr') {
    return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  }

  let toastTimer = null;
  function showToast(msg) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), 2600);
  }

  function pipMultiplier(pair) {
    const p = (pair || '').toUpperCase().trim();
    if (p.includes('JPY')) return 100;
    if (p.startsWith('XAU') || p.includes('GOLD')) return 10;
    if (p.startsWith('BTC') || p.startsWith('ETH') || p.startsWith('US30') || p.startsWith('NAS')) return 1;
    return 10000;
  }

  function computePipsAndRR({ pair, direction, entryPrice, stopLoss, takeProfit, exitPrice }) {
    const entry = parseFloat(entryPrice);
    const sl = parseFloat(stopLoss);
    const tp = parseFloat(takeProfit);
    const exit = parseFloat(exitPrice);
    const mult = pipMultiplier(pair);
    const dir = direction === 'SELL' ? -1 : 1;

    let pips = null;
    if (!isNaN(entry) && !isNaN(exit)) {
      pips = Math.round((exit - entry) * dir * mult * 10) / 10;
    }

    let rr = null;
    if (!isNaN(entry) && !isNaN(sl) && !isNaN(tp)) {
      const risk = Math.abs(entry - sl);
      const reward = Math.abs(tp - entry);
      if (risk > 0) rr = Math.round((reward / risk) * 100) / 100;
    } else if (!isNaN(entry) && !isNaN(sl) && !isNaN(exit)) {
      const risk = Math.abs(entry - sl);
      const actual = (exit - entry) * dir;
      if (risk > 0) rr = Math.round((actual / risk) * 100) / 100;
    }

    return { pips, rr };
  }

  function updateSyncStatusBadge() {
    const dot = $('syncStatusDot');
    const txt = $('syncStatusText');
    const badge = $('syncStatusBadge');
    if (state.settings.syncUrl && state.settings.syncPending) {
      dot.classList.add('pending');
      badge.classList.add('pending');
      txt.textContent = t('syncPending');
    } else if (state.settings.syncUrl && state.settings.lastSyncAt && navigator.onLine) {
      dot.classList.remove('pending');
      badge.classList.remove('pending');
      txt.textContent = t('syncOk');
    } else {
      dot.classList.remove('pending');
      badge.classList.remove('pending');
      txt.textContent = t('offlineReady');
    }
  }

  function applyI18n() {
    document.documentElement.lang = state.settings.lang;
    document.querySelectorAll('[data-i18n]').forEach((el) => {
      el.textContent = t(el.getAttribute('data-i18n'));
    });
    document.querySelectorAll('[data-i18n-placeholder]').forEach((el) => {
      el.setAttribute('placeholder', t(el.getAttribute('data-i18n-placeholder')));
    });
    $('langToggleBtn').textContent = state.settings.lang === 'bn' ? 'EN' : 'বাং';
    updateSyncStatusBadge();
  }

  async function applyTheme() {
    const root = document.documentElement;
    const theme = state.settings.theme === 'light' ? 'light' : 'dark';
    root.setAttribute('data-theme', theme);
    const ct = state.settings.customTheme || {};

    if (ct.enabled) {
      root.style.setProperty('--bg', ct.bg || '#0b1117');
      root.style.setProperty('--bg-elevated', ct.surface || '#15202b');
      root.style.setProperty('--surface', ct.surface || '#15202b');
      root.style.setProperty('--accent', ct.accent || '#38bdf8');
      root.style.setProperty('--text', ct.text || '#f1f5f9');
    } else {
      ['--bg', '--bg-elevated', '--surface', '--accent', '--text'].forEach((p) => root.style.removeProperty(p));
    }

    const meta = $('themeColorMeta');
    if (meta) meta.setAttribute('content', ct.enabled ? (ct.bg || '#0b1117') : (theme === 'light' ? '#f3f6fa' : '#0b1117'));

    // Wallpaper handling
    const wpLayer = $('wallpaperLayer');
    const wpOverlay = $('wallpaperOverlay');
    if (state.wallpaperObjectUrl) {
      URL.revokeObjectURL(state.wallpaperObjectUrl);
      state.wallpaperObjectUrl = null;
    }

    if (ct.wallpaperMediaId) {
      const rec = await FXDB.getMedia(ct.wallpaperMediaId);
      if (rec && rec.blob) {
        state.wallpaperObjectUrl = URL.createObjectURL(rec.blob);
        wpLayer.style.backgroundImage = `url("${state.wallpaperObjectUrl}")`;
        wpLayer.style.filter = `blur(${Number(ct.wallpaperBlur) || 0}px)`;
        wpLayer.classList.add('active');
        wpOverlay.style.opacity = String(ct.wallpaperOverlay ?? 0.65);
        document.body.classList.add('has-wallpaper');
        $('removeWallpaperBtn').classList.remove('hidden');
      } else {
        wpLayer.classList.remove('active');
        wpOverlay.style.opacity = '0';
        document.body.classList.remove('has-wallpaper');
        $('removeWallpaperBtn').classList.add('hidden');
      }
    } else {
      wpLayer.classList.remove('active');
      wpLayer.style.backgroundImage = '';
      wpOverlay.style.opacity = '0';
      document.body.classList.remove('has-wallpaper');
      $('removeWallpaperBtn').classList.add('hidden');
    }

    // Sync inputs
    $('colorBgInput').value = ct.bg || '#0b1117';
    $('colorSurfaceInput').value = ct.surface || '#15202b';
    $('colorAccentInput').value = ct.accent || '#38bdf8';
    $('colorTextInput').value = ct.text || '#f1f5f9';
    $('wallpaperOverlayRange').value = ct.wallpaperOverlay ?? 0.65;
    $('wallpaperBlurRange').value = ct.wallpaperBlur ?? 0;
  }

  function switchView(viewName) {
    state.activeView = viewName;
    document.querySelectorAll('.view').forEach((v) => v.classList.remove('active'));
    const target = $(`view-${viewName}`);
    if (target) target.classList.add('active');
    document.querySelectorAll('.nav-item').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.view === viewName);
    });
    window.scrollTo({ top: 0, behavior: 'instant' });
  }

  function getSortedTrades(asc = false) {
    return [...getAccountTrades()].sort((a, b) => {
      const da = new Date(a.date || 0).getTime();
      const db = new Date(b.date || 0).getTime();
      return asc ? da - db : db - da;
    });
  }

  function computeFundsTotals() {
    let totalDeposit = 0;
    let totalWithdrawal = 0;
    getAccountFunds().forEach((f) => {
      const amt = Number(f.amount) || 0;
      if (f.type === 'withdrawal') totalWithdrawal += amt;
      else totalDeposit += amt;
    });
    return { totalDeposit, totalWithdrawal };
  }

  function computeStats() {
    const closed = getSortedTrades(true).filter((tr) => tr.result !== 'OPEN');
    const wins = closed.filter((tr) => tr.result === 'WIN');
    const losses = closed.filter((tr) => tr.result === 'LOSS');
    const bes = closed.filter((tr) => tr.result === 'BE');

    let grossProfit = 0;
    let grossLoss = 0;
    let netPnl = 0;
    let rrSum = 0;
    let rrCount = 0;

    const acc = getActiveAccount();
    const { totalDeposit, totalWithdrawal } = computeFundsTotals();
    const startBal = acc ? (Number(acc.startingBalance) || 0) : (Number(state.settings.startingBalance) || 0);
    const baseCapital = startBal + totalDeposit - totalWithdrawal;

    let equity = baseCapital;
    let peak = baseCapital;
    let maxDDPct = 0;
    const equityPoints = [baseCapital];

    closed.forEach((tr) => {
      const pnl = Number(tr.pnl) || 0;
      netPnl += pnl;
      if (pnl > 0) grossProfit += pnl;
      if (pnl < 0) grossLoss += Math.abs(pnl);

      const rr = Number(tr.rr);
      if (!isNaN(rr) && rr > 0) {
        rrSum += rr;
        rrCount++;
      }

      equity += pnl;
      equityPoints.push(equity);
      if (equity > peak) peak = equity;
      if (peak > 0) {
        const dd = ((peak - equity) / peak) * 100;
        if (dd > maxDDPct) maxDDPct = dd;
      }
    });

    const totalClosed = closed.length;
    const decided = wins.length + losses.length;
    const winRate = decided > 0 ? (wins.length / decided) * 100 : 0;
    const profitFactor = grossLoss > 0 ? grossProfit / grossLoss : grossProfit > 0 ? Infinity : 0;
    const avgRR = rrCount > 0 ? rrSum / rrCount : 0;

    return {
      totalTrades: state.trades.length,
      totalClosed,
      wins: wins.length,
      losses: losses.length,
      bes: bes.length,
      netPnl,
      totalDeposit,
      totalWithdrawal,
      balance: baseCapital + netPnl,
      winRate,
      profitFactor,
      avgRR,
      maxDDPct,
      equityPoints
    };
  }

  function renderEquityChart(points) {
    const wrap = $('equityChartWrap');
    if (!points || points.length < 2) {
      wrap.innerHTML = `<div class="empty-chart">${escapeHtml(t('equityEmpty'))}</div>`;
      return;
    }

    const w = 440;
    const h = 160;
    const padX = 12;
    const padY = 16;
    const minVal = Math.min(...points);
    const maxVal = Math.max(...points);
    const range = maxVal - minVal || 1;

    const coords = points.map((v, i) => {
      const x = padX + (i / (points.length - 1)) * (w - padX * 2);
      const y = h - padY - ((v - minVal) / range) * (h - padY * 2);
      return [x, y];
    });

    const linePath = coords.map(([x, y], i) => `${i === 0 ? 'M' : 'L'}${x.toFixed(1)},${y.toFixed(1)}`).join(' ');
    const areaPath = `${linePath} L${coords[coords.length - 1][0].toFixed(1)},${(h - padY).toFixed(1)} L${coords[0][0].toFixed(1)},${(h - padY).toFixed(1)} Z`;

    const isPositive = points[points.length - 1] >= points[0];
    const stroke = isPositive ? 'var(--win)' : 'var(--loss)';
    const stopColor = isPositive ? '#10b981' : '#f43f5e';
    const [lastX, lastY] = coords[coords.length - 1];

    wrap.innerHTML = `
      <svg viewBox="0 0 ${w} ${h}" role="img" aria-label="Equity curve">
        <defs>
          <linearGradient id="eqGrad" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stop-color="${stopColor}" stop-opacity="0.28"/>
            <stop offset="100%" stop-color="${stopColor}" stop-opacity="0.0"/>
          </linearGradient>
        </defs>
        <line x1="${padX}" y1="${padY}" x2="${w - padX}" y2="${padY}" stroke="var(--border)" stroke-dasharray="3,3"/>
        <line x1="${padX}" y1="${(h / 2).toFixed(1)}" x2="${w - padX}" y2="${(h / 2).toFixed(1)}" stroke="var(--border)" stroke-dasharray="3,3"/>
        <line x1="${padX}" y1="${h - padY}" x2="${w - padX}" y2="${h - padY}" stroke="var(--border)"/>
        <path d="${areaPath}" fill="url(#eqGrad)"/>
        <path d="${linePath}" fill="none" stroke="${stroke}" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>
        <circle cx="${lastX.toFixed(1)}" cy="${lastY.toFixed(1)}" r="4.5" fill="${stroke}" stroke="var(--surface)" stroke-width="2"/>
      </svg>
    `;
  }

  function tradeMediaCount(tr) {
    const arrCount = Array.isArray(tr.media) ? tr.media.length : 0;
    const legacy = tr.screenshot ? 1 : 0;
    return arrCount + legacy;
  }

  function renderTradeItemHtml(tr) {
    const dirClass = tr.direction === 'SELL' ? 'badge-sell' : 'badge-buy';
    let pnlClass = 'neutral';
    let resBadge = '';
    if (tr.result === 'WIN') pnlClass = 'pos';
    else if (tr.result === 'LOSS') pnlClass = 'neg';
    else if (tr.result === 'BE') resBadge = `<span class="badge badge-be">BE</span>`;
    else if (tr.result === 'OPEN') resBadge = `<span class="badge badge-open">${escapeHtml(t('open'))}</span>`;

    const pnlText = tr.result === 'OPEN' ? t('open') : formatMoney(tr.pnl, true);
    const pipsVal = tr.pips !== '' && tr.pips !== null && tr.pips !== undefined ? `${Number(tr.pips) > 0 ? '+' : ''}${tr.pips} pips` : '';
    const subParts = [formatDateShort(tr.date)];
    if (tr.session) subParts.push(tr.session);
    if (tr.strategy) subParts.push(tr.strategy);
    if (tr.tag) subParts.push(tr.tag);

    const mCount = tradeMediaCount(tr);

    return `
      <button type="button" class="trade-item" data-trade-id="${escapeHtml(tr.id)}">
        <div class="trade-left">
          <div class="trade-top">
            <span class="trade-pair">${escapeHtml(tr.pair)}</span>
            <span class="badge ${dirClass}">${escapeHtml(tr.direction)}</span>
            ${resBadge}
            ${tr.rr ? `<span class="badge badge-tag tabular">1:${escapeHtml(tr.rr)}</span>` : ''}
            ${mCount > 0 ? `<span class="badge badge-tag">Media (${mCount})</span>` : ''}
          </div>
          <div class="trade-sub">${escapeHtml(subParts.join(' · '))}</div>
        </div>
        <div class="trade-right tabular">
          <div class="trade-pnl ${pnlClass}">${escapeHtml(pnlText)}</div>
          ${pipsVal ? `<div class="trade-pips">${escapeHtml(pipsVal)}</div>` : ''}
        </div>
      </button>
    `;
  }

  function renderDashboardCustomSections() {
    const wrap = $('dashboardCustomSections');
    if (!state.customSections.length) {
      wrap.innerHTML = '';
      return;
    }

    wrap.innerHTML = state.customSections.map((sec) => {
      const itemsHtml = (sec.items || []).map((item) => `
        <div class="checklist-item ${item.done ? 'done' : ''}">
          <label>
            <input type="checkbox" data-sec-id="${escapeHtml(sec.id)}" data-item-id="${escapeHtml(item.id)}" ${item.done ? 'checked' : ''}>
            <span>${escapeHtml(item.text)}</span>
          </label>
        </div>
      `).join('');
      return `
        <div class="card">
          <h3 class="section-title" style="margin-bottom:6px">${escapeHtml(sec.title)}</h3>
          ${itemsHtml || `<div class="meta-line" style="margin:0">—</div>`}
        </div>
      `;
    }).join('');
  }

  function renderDashboard() {
    const s = computeStats();
    const netEl = $('statNetPnl');
    netEl.textContent = formatMoney(s.netPnl, true);
    netEl.className = `hero-value tabular ${s.netPnl > 0 ? 'pos' : s.netPnl < 0 ? 'neg' : ''}`;

    $('statBalance').textContent = formatMoney(s.balance);
    $('statTotalDeposit').textContent = formatMoney(s.totalDeposit);
    $('statTotalWithdrawal').textContent = formatMoney(s.totalWithdrawal);

    $('statWinRate').textContent = `${s.winRate.toFixed(1)}%`;
    $('statWinRate').className = `stat-val tabular ${s.winRate >= 50 ? 'pos' : s.totalClosed > 0 ? 'neg' : ''}`;

    $('statProfitFactor').textContent = s.profitFactor === Infinity ? '∞' : s.profitFactor.toFixed(2);
    $('statTotalTrades').textContent = String(s.totalTrades);
    $('statAvgRR').textContent = s.avgRR > 0 ? `1:${s.avgRR.toFixed(2)}` : '0.00';
    $('statDrawdown').textContent = `DD: ${s.maxDDPct.toFixed(1)}%`;

    renderEquityChart(s.equityPoints);

    const total = s.wins + s.losses + s.bes;
    if (total > 0) {
      $('splitBar').innerHTML = `
        <div class="split-seg-win" style="width:${(s.wins / total) * 100}%"></div>
        <div class="split-seg-loss" style="width:${(s.losses / total) * 100}%"></div>
        <div class="split-seg-be" style="width:${(s.bes / total) * 100}%"></div>
      `;
      $('splitLegend').innerHTML = `
        <span><i class="dot win"></i>${escapeHtml(t('wins'))}: ${s.wins}</span>
        <span><i class="dot loss"></i>${escapeHtml(t('losses'))}: ${s.losses}</span>
        <span><i class="dot be"></i>${escapeHtml(t('be'))}: ${s.bes}</span>
      `;
    } else {
      $('splitBar').innerHTML = '';
      $('splitLegend').innerHTML = '';
    }

    renderDashboardCustomSections();

    const lastB = state.settings.lastBackupAt ? new Date(state.settings.lastBackupAt).getTime() : 0;
    const sevenDays = 7 * 24 * 60 * 60 * 1000;
    const needsBackup = !state.settings.syncUrl && state.trades.length >= 5 && (!lastB || Date.now() - lastB > sevenDays);
    $('backupReminderBanner').classList.toggle('hidden', !needsBackup);

    const recent = getSortedTrades(false).slice(0, 5);
    const listEl = $('recentTradesList');
    if (recent.length === 0) {
      listEl.innerHTML = `<div class="empty-state"><h3>${escapeHtml(t('noTradesTitle'))}</h3><p>${escapeHtml(t('noTradesSub'))}</p></div>`;
    } else {
      listEl.innerHTML = recent.map(renderTradeItemHtml).join('');
    }
  }

  function renderJournal() {
    const q = state.searchQuery.trim().toLowerCase();
    const filtered = getSortedTrades(false).filter((tr) => {
      if (state.resultFilter !== 'ALL' && tr.result !== state.resultFilter) return false;
      if (state.filterPair && tr.pair !== state.filterPair) return false;
      if (state.filterSession && tr.session !== state.filterSession) return false;
      if (state.filterTag && (tr.tag || '') !== state.filterTag) return false;
      if (state.filterMonth && !String(tr.date || '').startsWith(state.filterMonth)) return false;
      if (!q) return true;
      const hay = `${tr.pair} ${tr.strategy} ${tr.session} ${tr.emotion} ${tr.tag || ''} ${tr.notes} ${tr.direction}`.toLowerCase();
      return hay.includes(q);
    });

    const listEl = $('journalTradesList');
    listEl.innerHTML = filtered.length === 0
      ? `<div class="empty-state"><h3>${escapeHtml(t('noTradesTitle'))}</h3><p>${escapeHtml(t('noTradesSub'))}</p></div>`
      : filtered.map(renderTradeItemHtml).join('');
  }

  function renderBreakdown(containerId, field) {
    const el = $(containerId);
    const closed = getAccountTrades().filter((tr) => tr.result !== 'OPEN');
    if (closed.length === 0) {
      el.innerHTML = `<div class="meta-line">${escapeHtml(t('noDataYet'))}</div>`;
      return;
    }

    const groups = new Map();
    closed.forEach((tr) => {
      const key = (tr[field] || 'Other').trim() || 'Other';
      if (!groups.has(key)) groups.set(key, { key, count: 0, wins: 0, pnl: 0 });
      const g = groups.get(key);
      g.count++;
      if (tr.result === 'WIN') g.wins++;
      g.pnl += Number(tr.pnl) || 0;
    });

    const rows = Array.from(groups.values()).sort((a, b) => b.pnl - a.pnl);
    const maxAbs = Math.max(...rows.map((r) => Math.abs(r.pnl)), 1);

    el.innerHTML = rows.map((r) => {
      const wr = r.count > 0 ? Math.round((r.wins / r.count) * 100) : 0;
      const pct = Math.max(4, Math.round((Math.abs(r.pnl) / maxAbs) * 100));
      const color = r.pnl >= 0 ? 'var(--win)' : 'var(--loss)';
      const cls = r.pnl >= 0 ? 'text-pos' : 'text-neg';
      return `
        <div class="breakdown-row">
          <div class="breakdown-top">
            <div>
              <span class="breakdown-name">${escapeHtml(r.key)}</span>
              <span class="breakdown-meta tabular">${r.count} ${escapeHtml(t('tradesCount'))} · ${wr}%</span>
            </div>
            <strong class="tabular ${cls}">${escapeHtml(formatMoney(r.pnl, true))}</strong>
          </div>
          <div class="breakdown-bar-bg">
            <div class="breakdown-bar-fill" style="width:${pct}%; background:${color}"></div>
          </div>
        </div>
      `;
    }).join('');
  }

  function renderAnalytics() {
    renderBreakdown('analyticsPair', 'pair');
    renderBreakdown('analyticsSession', 'session');
    renderBreakdown('analyticsStrategy', 'strategy');
    renderBreakdown('analyticsEmotion', 'emotion');
    renderBreakdown('analyticsTag', 'tag');
  }

  function renderCategoryOptions() {
    const cats = state.customCategories || FXDB.DEFAULT_CATEGORIES;
    $('pairChips').innerHTML = (cats.pairs || []).map((p) =>
      `<button type="button" class="pair-chip" data-pair="${escapeHtml(p)}">${escapeHtml(p)}</button>`
    ).join('');
    $('sessionSelect').innerHTML = (cats.sessions || []).map((s) =>
      `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`
    ).join('');
    $('strategyList').innerHTML = (cats.strategies || []).map((s) =>
      `<option value="${escapeHtml(s)}"></option>`
    ).join('');
    $('emotionSelect').innerHTML = (cats.emotions || []).map((em) =>
      `<option value="${escapeHtml(em)}">${escapeHtml(em)}</option>`
    ).join('');
    $('tagSelect').innerHTML = `<option value="">—</option>` + (cats.tags || []).map((tg) =>
      `<option value="${escapeHtml(tg)}">${escapeHtml(tg)}</option>`
    ).join('');
  }

  function renderCustomSectionsManager() {
    const wrap = $('customSectionsManager');
    if (!state.customSections.length) {
      wrap.innerHTML = `<div class="meta-line">—</div>`;
      return;
    }
    wrap.innerHTML = state.customSections.map((sec) => {
      const itemsHtml = (sec.items || []).map((item) => `
        <div class="checklist-item ${item.done ? 'done' : ''}">
          <label>
            <input type="checkbox" data-mgr-sec="${escapeHtml(sec.id)}" data-mgr-item="${escapeHtml(item.id)}" ${item.done ? 'checked' : ''}>
            <span>${escapeHtml(item.text)}</span>
          </label>
          <button type="button" class="tiny-btn" data-del-item="${escapeHtml(item.id)}" data-del-sec="${escapeHtml(sec.id)}">✕</button>
        </div>
      `).join('');
      return `
        <div class="custom-section-card">
          <div class="custom-section-head">
            <span class="custom-section-title">${escapeHtml(sec.title)}</span>
            <button type="button" class="tiny-btn" data-remove-section="${escapeHtml(sec.id)}">${escapeHtml(t('deleteTrade'))}</button>
          </div>
          ${itemsHtml}
          <div class="inline-add">
            <input type="text" class="form-control" data-new-item-input="${escapeHtml(sec.id)}" placeholder="${escapeHtml(t('itemPlaceholder'))}">
            <button type="button" class="btn btn-secondary btn-sm" data-add-item-btn="${escapeHtml(sec.id)}">${escapeHtml(t('addItem'))}</button>
          </div>
        </div>
      `;
    }).join('');
  }

  function renderCustomCategoriesManager() {
    const cats = state.customCategories || FXDB.DEFAULT_CATEGORIES;
    const defs = [
      { key: 'pairs', label: t('catPairs') },
      { key: 'sessions', label: t('catSessions') },
      { key: 'strategies', label: t('catStrategies') },
      { key: 'emotions', label: t('catEmotions') },
      { key: 'tags', label: t('catTags') }
    ];
    $('customCategoriesManager').innerHTML = defs.map(({ key, label }) => `
      <div class="cat-group">
        <div class="meta-line" style="margin:0; font-weight:600; color:var(--text)">${escapeHtml(label)}</div>
        <div class="cat-chip-wrap">
          ${(cats[key] || []).map((val) => `
            <span class="cat-chip">
              ${escapeHtml(val)}
              <button type="button" data-del-cat="${key}" data-val="${escapeHtml(val)}" aria-label="Remove">×</button>
            </span>
          `).join('')}
        </div>
        <div class="inline-add">
          <input type="text" class="form-control" data-cat-input="${key}" placeholder="${escapeHtml(t('addCatPlaceholder'))}">
          <button type="button" class="btn btn-secondary btn-sm" data-add-cat="${key}">+</button>
        </div>
      </div>
    `).join('');
  }

  function renderSettings() {
    $('startingBalanceInput').value = state.settings.startingBalance ?? 1000;
    $('currencySelect').value = state.settings.currency || '$';
    $('syncUrlInput').value = state.settings.syncUrl || '';
    $('autoSyncCheckbox').checked = state.settings.autoSync !== false;
    $('syncMediaCheckbox').checked = state.settings.syncMediaToDrive !== false;
    $('lastBackupLabel').textContent = state.settings.lastBackupAt ? formatDateShort(state.settings.lastBackupAt) : t('never');
    $('lastSyncLabel').textContent = state.settings.lastSyncAt ? formatDateShort(state.settings.lastSyncAt) : t('never');
    $('appsScriptPreview').textContent = APPS_SCRIPT_CODE;
    renderCustomSectionsManager();
    renderCustomCategoriesManager();
    renderCategoryOptions();
  }

  function renderAll() {
    applyI18n();
    applyTheme();
    renderDashboard();
    renderJournal();
    renderAnalytics();
    renderSettings();
    updateSyncStatusBadge();
    if (typeof renderProWidgets === 'function') renderProWidgets();
  }

  // ---- Media Rendering (Images, Voice Notes, Videos) ----
  function clearFormObjectUrls() {
    state.objectUrls.forEach((u) => URL.revokeObjectURL(u));
    state.objectUrls = [];
  }

  async function renderFormMedia() {
    clearFormObjectUrls();
    const photosGrid = $('photosGrid');
    const audioList = $('audioList');
    const videoList = $('videoList');
    photosGrid.innerHTML = '';
    audioList.innerHTML = '';
    videoList.innerHTML = '';

    for (const item of state.formMedia) {
      let src = null;
      if (item.legacyDataUrl) {
        src = item.legacyDataUrl;
      } else if (item.id) {
        const rec = await FXDB.getMedia(item.id);
        if (rec && rec.blob) {
          src = URL.createObjectURL(rec.blob);
          state.objectUrls.push(src);
        }
      }
      if (!src) continue;

      if (item.type === 'image') {
        const div = document.createElement('div');
        div.className = 'media-thumb';
        div.innerHTML = `<img src="${src}" alt="Chart screenshot" data-zoom-src="${src}"><button type="button" class="media-remove-btn" data-remove-media="${escapeHtml(item.id)}">×</button>`;
        photosGrid.appendChild(div);
      } else if (item.type === 'audio') {
        const div = document.createElement('div');
        div.className = 'media-card';
        div.innerHTML = `
          <div class="media-card-head">
            <span>${escapeHtml(item.name || 'Voice Note')}</span>
            <button type="button" class="tiny-btn" data-remove-media="${escapeHtml(item.id)}">×</button>
          </div>
          <audio controls preload="metadata" src="${src}"></audio>
        `;
        audioList.appendChild(div);
      } else if (item.type === 'video') {
        const div = document.createElement('div');
        div.className = 'media-card';
        div.innerHTML = `
          <div class="media-card-head">
            <span>${escapeHtml(item.name || 'Video Note')}</span>
            <button type="button" class="tiny-btn" data-remove-media="${escapeHtml(item.id)}">×</button>
          </div>
          <video controls playsinline preload="metadata" src="${src}"></video>
        `;
        videoList.appendChild(div);
      }
    }
  }

  function compressImageToBlob(file, maxWidth = 1200, quality = 0.78) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          const ratio = Math.min(1, maxWidth / img.width);
          const canvas = document.createElement('canvas');
          canvas.width = Math.round(img.width * ratio);
          canvas.height = Math.round(img.height * ratio);
          canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
          canvas.toBlob((blob) => {
            if (blob) resolve(blob);
            else reject(new Error('toBlob failed'));
          }, 'image/jpeg', quality);
        };
        img.onerror = reject;
        img.src = e.target.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  async function addMediaBlob(blob, type, name, mimeType) {
    const id = uid('md');
    const record = { id, type, name, mimeType: mimeType || blob.type || 'application/octet-stream', blob, createdAt: new Date().toISOString() };
    await FXDB.saveMedia(record);
    state.formMedia.push({ id, type, name, mimeType: record.mimeType, driveUploaded: false });
    await renderFormMedia();

    if (state.settings.syncMediaToDrive && state.settings.syncUrl && navigator.onLine) {
      uploadMediaToDrive(record).catch(() => {});
    }
  }

  function blobToBase64(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onloadend = () => {
        const res = String(reader.result || '');
        const idx = res.indexOf(',');
        resolve(idx >= 0 ? res.slice(idx + 1) : res);
      };
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  }

  async function uploadMediaToDrive(record) {
    const url = (state.settings.syncUrl || '').trim();
    if (!url || !record || !record.blob) return;
    const base64 = await blobToBase64(record.blob);
    const ext = record.type === 'image' ? 'jpg' : record.type === 'audio' ? 'webm' : 'mp4';
    const filename = `${record.id}_${(record.name || record.type).replace(/[^a-zA-Z0-9._-]/g, '_')}.${ext}`;
    await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'uploadMedia',
        filename,
        mimeType: record.mimeType,
        base64
      })
    });
  }

  // Live Voice Recorder
  async function startVoiceRecording() {
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      showToast(t('micError'));
      return;
    }
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      state.recChunks = [];
      const mr = new MediaRecorder(stream);
      state.mediaRecorder = mr;
      mr.ondataavailable = (e) => {
        if (e.data && e.data.size > 0) state.recChunks.push(e.data);
      };
      mr.onstop = async () => {
        stream.getTracks().forEach((tr) => tr.stop());
        clearInterval(state.recTimer);
        $('voiceRecordBar').classList.add('hidden');
        const mime = mr.mimeType || 'audio/webm';
        const blob = new Blob(state.recChunks, { type: mime });
        if (blob.size > 0) {
          await addMediaBlob(blob, 'audio', `Voice ${new Date().toLocaleTimeString()}`, mime);
          showToast(t('toastSaved'));
        }
      };
      mr.start();
      state.recSeconds = 0;
      $('voiceTimer').textContent = '00:00';
      $('voiceRecordBar').classList.remove('hidden');
      state.recTimer = setInterval(() => {
        state.recSeconds++;
        const m = String(Math.floor(state.recSeconds / 60)).padStart(2, '0');
        const s = String(state.recSeconds % 60).padStart(2, '0');
        $('voiceTimer').textContent = `${m}:${s}`;
      }, 1000);
    } catch (_e) {
      showToast(t('micError'));
    }
  }

  function stopVoiceRecording() {
    if (state.mediaRecorder && state.mediaRecorder.state !== 'inactive') {
      state.mediaRecorder.stop();
    }
  }

  // ---- Trade Dialog Helpers ----
  function setDirectionUI(dir) {
    state.formDirection = dir;
    $('directionGroup').querySelectorAll('.seg-btn').forEach((btn) => {
      btn.classList.remove('active-buy', 'active-sell');
      if (btn.dataset.val === dir) btn.classList.add(dir === 'BUY' ? 'active-buy' : 'active-sell');
    });
  }

  function setResultUI(res) {
    state.formResult = res;
    $('resultGroup').querySelectorAll('.seg-btn').forEach((btn) => {
      btn.classList.remove('active-win', 'active-loss', 'active-be', 'active-open');
      if (btn.dataset.val === res) btn.classList.add(`active-${res.toLowerCase()}`);
    });
  }

  function updateAutoCalc() {
    const { pips, rr } = computePipsAndRR({
      pair: $('pairInput').value,
      direction: state.formDirection,
      entryPrice: $('entryInput').value,
      stopLoss: $('slInput').value,
      takeProfit: $('tpInput').value,
      exitPrice: $('exitInput').value
    });

    if (pips !== null || rr !== null) {
      $('autoCalcBar').classList.remove('hidden');
      $('calcPipsText').textContent = pips !== null ? `Pips: ${pips > 0 ? '+' : ''}${pips}` : 'Pips: —';
      $('calcRRText').textContent = rr !== null ? `R:R: 1:${rr}` : 'R:R: —';
      if (pips !== null && !$('pipsInput').matches(':focus')) $('pipsInput').value = pips;
    } else {
      $('autoCalcBar').classList.add('hidden');
    }
  }

  async function openTradeDialog(trade = null) {
    renderCategoryOptions();
    state.editingId = trade ? trade.id : null;
    $('tradeDialogTitle').textContent = trade ? t('editTrade') : t('newTrade');
    $('saveTradeBtn').textContent = trade ? t('updateTrade') : t('saveTrade');
    $('deleteTradeBtn').classList.toggle('hidden', !trade);

    $('tradeIdInput').value = trade ? trade.id : '';
    $('pairInput').value = trade ? trade.pair : '';
    $('dateInput').value = trade && trade.date ? trade.date.slice(0, 16) : toLocalDateTimeInput(new Date());
    $('lotInput').value = trade && trade.lotSize !== undefined ? trade.lotSize : '';
    $('entryInput').value = trade && trade.entryPrice !== undefined ? trade.entryPrice : '';
    $('exitInput').value = trade && trade.exitPrice !== undefined ? trade.exitPrice : '';
    $('slInput').value = trade && trade.stopLoss !== undefined ? trade.stopLoss : '';
    $('tpInput').value = trade && trade.takeProfit !== undefined ? trade.takeProfit : '';
    $('pnlInput').value = trade && trade.pnl !== undefined ? trade.pnl : '';
    $('pipsInput').value = trade && trade.pips !== undefined ? trade.pips : '';
    $('sessionSelect').value = (trade && trade.session) || (state.customCategories.sessions[0] || 'London');
    $('strategyInput').value = (trade && trade.strategy) || '';
    $('emotionSelect').value = (trade && trade.emotion) || (state.customCategories.emotions[0] || 'Disciplined');
    $('tagSelect').value = (trade && trade.tag) || '';
    $('notesInput').value = (trade && trade.notes) || '';

    state.formMedia = [];
    if (trade) {
      if (Array.isArray(trade.media)) state.formMedia = trade.media.map((m) => ({ ...m }));
      if (trade.screenshot) {
        state.formMedia.push({ id: 'legacy_shot', type: 'image', name: 'Chart', legacyDataUrl: trade.screenshot });
      }
    }

    setDirectionUI((trade && trade.direction) || 'BUY');
    setResultUI((trade && trade.result) || 'WIN');
    updateAutoCalc();
    await renderFormMedia();

    const dlg = $('tradeDialog');
    if (typeof dlg.showModal === 'function') dlg.showModal();
    else dlg.setAttribute('open', '');
  }

  function closeTradeDialog() {
    stopVoiceRecording();
    clearFormObjectUrls();
    const dlg = $('tradeDialog');
    if (typeof dlg.close === 'function') dlg.close();
    else dlg.removeAttribute('open');
  }

  // ---- Wallet (Deposits & Withdrawals) ----
  function setFundTypeUI(type) {
    state.formFundType = type;
    $('fundTypeGroup').querySelectorAll('.seg-btn').forEach((btn) => {
      btn.classList.remove('active-buy', 'active-sell');
      if (btn.dataset.val === type) {
        btn.classList.add(type === 'deposit' ? 'active-buy' : 'active-sell');
      }
    });
  }

  function renderFundsHistory() {
    const el = $('fundsHistoryList');
    const sorted = [...state.funds].sort((a, b) => new Date(b.date || 0) - new Date(a.date || 0));
    if (!sorted.length) {
      el.innerHTML = `<div class="meta-line" style="text-align:center">${escapeHtml(t('walletEmpty'))}</div>`;
      return;
    }
    el.innerHTML = sorted.map((f) => {
      const isW = f.type === 'withdrawal';
      return `
        <div class="fund-item">
          <div class="fund-item-left">
            <div class="fund-item-title">${escapeHtml(isW ? t('withdrawal') : t('deposit'))}${f.method ? ` · ${escapeHtml(f.method)}` : ''}</div>
            <div class="fund-item-sub">${escapeHtml(formatDateShort(f.date))}${f.note ? ` · ${escapeHtml(f.note)}` : ''}</div>
          </div>
          <div class="fund-item-right">
            <strong class="tabular ${isW ? 'text-neg' : 'text-pos'}">${escapeHtml(formatMoney(isW ? -Math.abs(f.amount) : Math.abs(f.amount), true))}</strong>
            <button type="button" class="tiny-btn" data-del-fund="${escapeHtml(f.id)}">✕</button>
          </div>
        </div>
      `;
    }).join('');
  }

  function openWalletDialog(defaultType = 'deposit') {
    setFundTypeUI(defaultType);
    $('fundDateInput').value = toLocalDateTimeInput(new Date());
    $('fundAmountInput').value = '';
    $('fundMethodInput').value = '';
    $('fundNoteInput').value = '';
    renderFundsHistory();
    const dlg = $('walletDialog');
    if (typeof dlg.showModal === 'function') dlg.showModal();
    else dlg.setAttribute('open', '');
  }

  // ---- Cloud Auto-Sync (Google Sheets + Drive) ----
  function scheduleAutoSync() {
    if (!state.settings.syncUrl || state.settings.autoSync === false) return;
    state.settings.syncPending = true;
    FXDB.saveSettings(state.settings);
    updateSyncStatusBadge();

    clearTimeout(state.syncDebounce);
    if (!navigator.onLine) return;

    state.syncDebounce = setTimeout(() => {
      syncPush(true);
    }, 1500);
  }

  async function syncPush(silent = false) {
    const url = (state.settings.syncUrl || '').trim();
    if (!url) {
      if (!silent) showToast(t('toastNoUrl'));
      return false;
    }
    try {
      const lightTrades = state.trades.map(({ screenshot, ...rest }) => ({
        ...rest,
        mediaCount: tradeMediaCount({ ...rest, screenshot })
      }));
      const cleanSettings = {
        startingBalance: state.settings.startingBalance,
        currency: state.settings.currency,
        lang: state.settings.lang,
        theme: state.settings.theme,
        customTheme: { ...state.settings.customTheme, wallpaperMediaId: null }
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          trades: lightTrades,
          funds: state.funds,
          customCategories: state.customCategories,
          customSections: state.customSections,
          settings: cleanSettings
        })
      });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      state.settings.lastSyncAt = new Date().toISOString();
      state.settings.syncPending = false;
      await FXDB.saveSettings(state.settings);
      updateSyncStatusBadge();
      renderSettings();
      if (!silent) showToast(t('toastSyncPushOk'));
      return true;
    } catch (_e) {
      state.settings.syncPending = true;
      await FXDB.saveSettings(state.settings);
      updateSyncStatusBadge();
      if (!silent) showToast(t('toastSyncFail'));
      return false;
    }
  }

  async function syncPull() {
    const url = (state.settings.syncUrl || '').trim();
    if (!url) {
      showToast(t('toastNoUrl'));
      return;
    }
    try {
      const res = await fetch(url);
      const data = await res.json();
      if (!data || !Array.isArray(data.trades)) throw new Error('Bad data');

      const localMap = new Map(state.trades.map((tr) => [tr.id, tr]));
      const mergedTrades = data.trades.filter((tr) => tr && tr.id && tr.pair).map((tr) => {
        const local = localMap.get(tr.id);
        return {
          ...tr,
          pnl: Number(tr.pnl) || 0,
          lotSize: tr.lotSize === '' ? '' : Number(tr.lotSize),
          screenshot: local ? local.screenshot : null,
          media: local && Array.isArray(local.media) ? local.media : (Array.isArray(tr.media) ? tr.media : [])
        };
      });
      await FXDB.saveTradesBulk(mergedTrades);
      state.trades = await FXDB.getAllTrades();

      if (Array.isArray(data.funds)) {
        state.funds = data.funds;
        await FXDB.saveFunds(state.funds);
      }
      if (data.customCategories && typeof data.customCategories === 'object') {
        state.customCategories = data.customCategories;
        await FXDB.saveCustomCategories(state.customCategories);
      }
      if (Array.isArray(data.customSections)) {
        state.customSections = data.customSections;
        await FXDB.saveCustomSections(state.customSections);
      }
      if (data.settings && typeof data.settings === 'object') {
        state.settings.startingBalance = data.settings.startingBalance ?? state.settings.startingBalance;
        state.settings.currency = data.settings.currency || state.settings.currency;
      }
      state.settings.lastSyncAt = new Date().toISOString();
      state.settings.syncPending = false;
      await FXDB.saveSettings(state.settings);
      renderAll();
      showToast(`${t('toastSyncPullOk')} ${mergedTrades.length}`);
    } catch (_e) {
      showToast(t('toastSyncFail'));
    }
  }

  // ---- Backup / Restore (JSON & CSV) ----
  function downloadFile(content, filename, mime) {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  async function exportJsonBackup() {
    const today = new Date().toISOString().slice(0, 10);
    const payload = {
      app: 'FX Journal',
      version: 2,
      exportedAt: new Date().toISOString(),
      settings: state.settings,
      customCategories: state.customCategories,
      customSections: state.customSections,
      funds: state.funds,
      trades: state.trades
    };
    downloadFile(JSON.stringify(payload, null, 2), `fx-journal-backup-${today}.json`, 'application/json');
    state.settings.lastBackupAt = new Date().toISOString();
    await FXDB.saveSettings(state.settings);
    renderAll();
    showToast(t('toastBackupDone'));
  }

  async function importJsonBackup(file) {
    try {
      const parsed = JSON.parse(await file.text());
      const incoming = Array.isArray(parsed) ? parsed : (Array.isArray(parsed.trades) ? parsed.trades : null);
      if (!incoming) throw new Error('Invalid format');

      const validTrades = incoming.filter((tr) => tr && tr.id && tr.pair);
      await FXDB.saveTradesBulk(validTrades);
      if (Array.isArray(parsed.funds)) {
        state.funds = parsed.funds;
        await FXDB.saveFunds(state.funds);
      }
      if (parsed.customCategories) {
        state.customCategories = parsed.customCategories;
        await FXDB.saveCustomCategories(state.customCategories);
      }
      if (Array.isArray(parsed.customSections)) {
        state.customSections = parsed.customSections;
        await FXDB.saveCustomSections(state.customSections);
      }
      if (parsed.settings && typeof parsed.settings === 'object') {
        state.settings.startingBalance = parsed.settings.startingBalance ?? state.settings.startingBalance;
        state.settings.currency = parsed.settings.currency || state.settings.currency;
        await FXDB.saveSettings(state.settings);
      }
      state.trades = await FXDB.getAllTrades();
      renderAll();
      scheduleAutoSync();
      showToast(`${t('toastImportDone')} ${validTrades.length}`);
    } catch (_e) {
      showToast(t('toastImportError'));
    }
  }

  function exportCsv() {
    const today = new Date().toISOString().slice(0, 10);
    const headers = ['Date','Pair','Direction','Lot','Entry','SL','TP','Exit','Result','PnL','Pips','RR','Session','Strategy','Emotion','Tag','Notes'];
    const esc = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const rows = [headers.join(',')];
    getSortedTrades(true).forEach((tr) => {
      rows.push([
        tr.date, tr.pair, tr.direction, tr.lotSize, tr.entryPrice, tr.stopLoss,
        tr.takeProfit, tr.exitPrice, tr.result, tr.pnl, tr.pips, tr.rr,
        tr.session, tr.strategy, tr.emotion, tr.tag || '', tr.notes
      ].map(esc).join(','));
    });
    downloadFile(rows.join('\n'), `fx-journal-${today}.csv`, 'text/csv;charset=utf-8;');
    showToast(t('toastCsvDone'));
  }

  function getSampleTrades() {
    const now = Date.now();
    const day = 86400000;
    return [
      { id: 'sample_1', date: new Date(now - 9 * day).toISOString().slice(0, 16), pair: 'EURUSD', direction: 'BUY', lotSize: 0.2, entryPrice: 1.0825, stopLoss: 1.0805, takeProfit: 1.0875, exitPrice: 1.0875, result: 'WIN', pnl: 100, pips: 50, rr: 2.5, session: 'London', strategy: 'Order Block', emotion: 'Disciplined', tag: 'A+ Setup', notes: 'Clean London sweep of Asian low.', media: [], updatedAt: new Date(now - 9 * day).toISOString() },
      { id: 'sample_2', date: new Date(now - 6 * day).toISOString().slice(0, 16), pair: 'XAUUSD', direction: 'SELL', lotSize: 0.05, entryPrice: 2354.0, stopLoss: 2362.0, takeProfit: 2338.0, exitPrice: 2362.0, result: 'LOSS', pnl: -40, pips: -80, rr: 2.0, session: 'New York', strategy: 'Breakout', emotion: 'FOMO', tag: 'Scalp', notes: 'Entered early before candle close.', media: [], updatedAt: new Date(now - 6 * day).toISOString() },
      { id: 'sample_3', date: new Date(now - 3 * day).toISOString().slice(0, 16), pair: 'GBPUSD', direction: 'BUY', lotSize: 0.25, entryPrice: 1.2680, stopLoss: 1.2660, takeProfit: 1.2730, exitPrice: 1.2720, result: 'WIN', pnl: 100, pips: 40, rr: 2.0, session: 'Overlap', strategy: 'Pullback', emotion: 'Confident', tag: 'Intraday', notes: 'Followed HTF bullish structure.', media: [], updatedAt: new Date(now - 3 * day).toISOString() }
    ];
  }

  // ---- Events ----
  function bindEvents() {
    document.querySelectorAll('.nav-item').forEach((btn) => btn.addEventListener('click', () => switchView(btn.dataset.view)));
    $('seeAllBtn').addEventListener('click', () => switchView('journal'));
    $('fabAddBtn').addEventListener('click', () => openTradeDialog(null));
    $('closeTradeDialogBtn').addEventListener('click', closeTradeDialog);
    $('quickBackupBtn').addEventListener('click', exportJsonBackup);

    // Wallet buttons
    $('quickDepositBtn').addEventListener('click', () => openWalletDialog('deposit'));
    $('openWalletDepositBtn').addEventListener('click', () => openWalletDialog('deposit'));
    $('quickWithdrawBtn').addEventListener('click', () => openWalletDialog('withdrawal'));
    $('openWalletWithdrawBtn').addEventListener('click', () => openWalletDialog('withdrawal'));
    $('closeWalletDialogBtn').addEventListener('click', () => $('walletDialog').close());
    $('walletDialog').addEventListener('click', (e) => { if (e.target === $('walletDialog')) $('walletDialog').close(); });
    $('fundTypeGroup').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (btn) setFundTypeUI(btn.dataset.val);
    });
    $('fundForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const amount = parseFloat($('fundAmountInput').value);
      if (isNaN(amount) || amount <= 0) return;
      state.funds.push({
        id: uid('fd'),
        accountId: (getActiveAccount() || {}).id || 'acc_default',
        type: state.formFundType,
        amount,
        date: $('fundDateInput').value || toLocalDateTimeInput(new Date()),
        method: $('fundMethodInput').value.trim(),
        note: $('fundNoteInput').value.trim()
      });
      await FXDB.saveFunds(state.funds);
      $('fundAmountInput').value = '';
      $('fundMethodInput').value = '';
      $('fundNoteInput').value = '';
      renderFundsHistory();
      renderDashboard();
      scheduleAutoSync();
      showToast(t('toastSaved'));
    });
    $('fundsHistoryList').addEventListener('click', async (e) => {
      const del = e.target.closest('[data-del-fund]');
      if (!del) return;
      if (!confirm(t('confirmDelete'))) return;
      state.funds = state.funds.filter((f) => f.id !== del.dataset.delFund);
      await FXDB.saveFunds(state.funds);
      renderFundsHistory();
      renderDashboard();
      scheduleAutoSync();
      showToast(t('toastDeleted'));
    });

    // Header toggles
    $('langToggleBtn').addEventListener('click', async () => {
      state.settings.lang = state.settings.lang === 'bn' ? 'en' : 'bn';
      await FXDB.saveSettings(state.settings);
      renderAll();
    });
    $('themeToggleBtn').addEventListener('click', async () => {
      state.settings.theme = state.settings.theme === 'dark' ? 'light' : 'dark';
      state.settings.customTheme.enabled = false;
      await FXDB.saveSettings(state.settings);
      applyTheme();
    });

    // Trade list clicks
    ['recentTradesList', 'journalTradesList'].forEach((listId) => {
      $(listId).addEventListener('click', (e) => {
        const card = e.target.closest('.trade-item');
        if (!card) return;
        const trade = state.trades.find((tr) => tr.id === card.dataset.tradeId);
        if (trade) openTradeDialog(trade);
      });
    });

    // Search & filter
    $('searchInput').addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      renderJournal();
    });
    $('resultFilters').addEventListener('click', (e) => {
      const pill = e.target.closest('.filter-pill');
      if (!pill) return;
      state.resultFilter = pill.dataset.filter;
      $('resultFilters').querySelectorAll('.filter-pill').forEach((p) => p.classList.toggle('active', p === pill));
      renderJournal();
    });

    // Trade form controls
    $('pairChips').addEventListener('click', (e) => {
      const chip = e.target.closest('.pair-chip');
      if (chip) { $('pairInput').value = chip.dataset.pair; updateAutoCalc(); }
    });
    $('directionGroup').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (btn) { setDirectionUI(btn.dataset.val); updateAutoCalc(); }
    });
    $('resultGroup').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      setResultUI(btn.dataset.val);
      const val = parseFloat($('pnlInput').value);
      if (btn.dataset.val === 'BE') $('pnlInput').value = 0;
      else if (btn.dataset.val === 'LOSS' && !isNaN(val) && val > 0) $('pnlInput').value = -val;
      else if (btn.dataset.val === 'WIN' && !isNaN(val) && val < 0) $('pnlInput').value = Math.abs(val);
    });
    ['pairInput', 'entryInput', 'exitInput', 'slInput', 'tpInput'].forEach((id) => $(id).addEventListener('input', updateAutoCalc));

    // Media buttons
    $('addPhotosBtn').addEventListener('click', () => $('photosInput').click());
    $('photosInput').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      for (const file of files) {
        try {
          const blob = await compressImageToBlob(file);
          await addMediaBlob(blob, 'image', file.name || 'Chart', 'image/jpeg');
        } catch (_err) {}
      }
      e.target.value = '';
    });

    $('recordVoiceBtn').addEventListener('click', startVoiceRecording);
    $('stopVoiceBtn').addEventListener('click', stopVoiceRecording);

    $('uploadAudioBtn').addEventListener('click', () => $('audioFileInput').click());
    $('audioFileInput').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) await addMediaBlob(file, 'audio', file.name || 'Audio', file.type);
      e.target.value = '';
    });

    $('recordVideoBtn').addEventListener('click', () => $('videoCaptureInput').click());
    $('videoCaptureInput').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) await addMediaBlob(file, 'video', file.name || 'Video', file.type);
      e.target.value = '';
    });

    $('uploadVideoBtn').addEventListener('click', () => $('videoFileInput').click());
    $('videoFileInput').addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      for (const file of files) {
        await addMediaBlob(file, 'video', file.name || 'Video', file.type);
      }
      e.target.value = '';
    });

    // Media remove / lightbox zoom
    ['photosGrid', 'audioList', 'videoList'].forEach((id) => {
      $(id).addEventListener('click', async (e) => {
        const zoom = e.target.closest('[data-zoom-src]');
        if (zoom) {
          $('lightboxImg').src = zoom.dataset.zoomSrc;
          $('lightboxDialog').showModal();
          return;
        }
        const rem = e.target.closest('[data-remove-media]');
        if (!rem) return;
        const mid = rem.dataset.removeMedia;
        if (mid !== 'legacy_shot') await FXDB.deleteMedia(mid);
        state.formMedia = state.formMedia.filter((m) => m.id !== mid);
        await renderFormMedia();
      });
    });
    $('lightboxDialog').addEventListener('click', () => $('lightboxDialog').close());

    // Save Trade
    $('tradeForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const pair = $('pairInput').value.trim().toUpperCase();
      if (!pair) { $('pairInput').focus(); return; }

      let pnl = parseFloat($('pnlInput').value);
      if (isNaN(pnl)) pnl = 0;
      if (state.formResult === 'LOSS' && pnl > 0) pnl = -pnl;
      if (state.formResult === 'WIN' && pnl < 0) pnl = Math.abs(pnl);
      if (state.formResult === 'BE' || state.formResult === 'OPEN') pnl = 0;

      const calc = computePipsAndRR({
        pair,
        direction: state.formDirection,
        entryPrice: $('entryInput').value,
        stopLoss: $('slInput').value,
        takeProfit: $('tpInput').value,
        exitPrice: $('exitInput').value
      });

      const legacyShotItem = state.formMedia.find((m) => m.id === 'legacy_shot');
      const mediaRefs = state.formMedia.filter((m) => m.id !== 'legacy_shot').map(({ legacyDataUrl, ...rest }) => rest);

      const manualPips = $('pipsInput').value.trim();
      const trade = {
        id: state.editingId || uid('tr'),
        date: $('dateInput').value || toLocalDateTimeInput(new Date()),
        pair,
        direction: state.formDirection,
        lotSize: $('lotInput').value === '' ? '' : Number($('lotInput').value),
        entryPrice: $('entryInput').value === '' ? '' : Number($('entryInput').value),
        stopLoss: $('slInput').value === '' ? '' : Number($('slInput').value),
        takeProfit: $('tpInput').value === '' ? '' : Number($('tpInput').value),
        exitPrice: $('exitInput').value === '' ? '' : Number($('exitInput').value),
        result: state.formResult,
        pnl,
        pips: manualPips !== '' ? Number(manualPips) : (calc.pips ?? ''),
        rr: calc.rr ?? '',
        session: $('sessionSelect').value,
        strategy: $('strategyInput').value.trim(),
        emotion: $('emotionSelect').value,
        tag: $('tagSelect').value,
        notes: $('notesInput').value.trim(),
        accountId: (getActiveAccount() || {}).id || 'acc_default',
        screenshot: legacyShotItem ? legacyShotItem.legacyDataUrl : null,
        media: mediaRefs,
        updatedAt: new Date().toISOString()
      };

      await FXDB.saveTrade(trade);
      state.trades = await FXDB.getAllTrades();
      closeTradeDialog();
      renderAll();
      scheduleAutoSync();
      showToast(t('toastSaved'));
    });

    $('deleteTradeBtn').addEventListener('click', async () => {
      if (!state.editingId || !confirm(t('confirmDelete'))) return;
      const existing = state.trades.find((tr) => tr.id === state.editingId);
      if (existing && Array.isArray(existing.media)) {
        for (const m of existing.media) await FXDB.deleteMedia(m.id);
      }
      await FXDB.deleteTrade(state.editingId);
      state.trades = await FXDB.getAllTrades();
      closeTradeDialog();
      renderAll();
      scheduleAutoSync();
      showToast(t('toastDeleted'));
    });

    // Dashboard Custom Section checkbox toggles
    $('dashboardCustomSections').addEventListener('change', async (e) => {
      const cb = e.target.closest('input[type="checkbox"][data-sec-id]');
      if (!cb) return;
      const sec = state.customSections.find((s) => s.id === cb.dataset.secId);
      const item = sec && (sec.items || []).find((i) => i.id === cb.dataset.itemId);
      if (item) {
        item.done = cb.checked;
        await FXDB.saveCustomSections(state.customSections);
        renderDashboardCustomSections();
        renderCustomSectionsManager();
        scheduleAutoSync();
      }
    });

    // Custom Sections Manager
    $('addSectionBtn').addEventListener('click', async () => {
      const title = $('newSectionInput').value.trim();
      if (!title) return;
      state.customSections.push({ id: uid('sec'), title, items: [] });
      $('newSectionInput').value = '';
      await FXDB.saveCustomSections(state.customSections);
      renderCustomSectionsManager();
      renderDashboardCustomSections();
      scheduleAutoSync();
      showToast(t('toastSaved'));
    });

    $('customSectionsManager').addEventListener('click', async (e) => {
      const remSec = e.target.closest('[data-remove-section]');
      if (remSec) {
        if (!confirm(t('confirmDelete'))) return;
        state.customSections = state.customSections.filter((s) => s.id !== remSec.dataset.removeSection);
        await FXDB.saveCustomSections(state.customSections);
        renderCustomSectionsManager();
        renderDashboardCustomSections();
        scheduleAutoSync();
        return;
      }
      const addBtn = e.target.closest('[data-add-item-btn]');
      if (addBtn) {
        const secId = addBtn.dataset.addItemBtn;
        const input = $('customSectionsManager').querySelector(`[data-new-item-input="${secId}"]`);
        const text = input ? input.value.trim() : '';
        if (!text) return;
        const sec = state.customSections.find((s) => s.id === secId);
        if (sec) {
          sec.items = sec.items || [];
          sec.items.push({ id: uid('it'), text, done: false });
          await FXDB.saveCustomSections(state.customSections);
          renderCustomSectionsManager();
          renderDashboardCustomSections();
          scheduleAutoSync();
        }
        return;
      }
      const delItem = e.target.closest('[data-del-item]');
      if (delItem) {
        const sec = state.customSections.find((s) => s.id === delItem.dataset.delSec);
        if (sec) {
          sec.items = (sec.items || []).filter((i) => i.id !== delItem.dataset.delItem);
          await FXDB.saveCustomSections(state.customSections);
          renderCustomSectionsManager();
          renderDashboardCustomSections();
          scheduleAutoSync();
        }
      }
    });

    $('customSectionsManager').addEventListener('change', async (e) => {
      const cb = e.target.closest('input[type="checkbox"][data-mgr-sec]');
      if (!cb) return;
      const sec = state.customSections.find((s) => s.id === cb.dataset.mgrSec);
      const item = sec && (sec.items || []).find((i) => i.id === cb.dataset.mgrItem);
      if (item) {
        item.done = cb.checked;
        await FXDB.saveCustomSections(state.customSections);
        renderCustomSectionsManager();
        renderDashboardCustomSections();
        scheduleAutoSync();
      }
    });

    // Custom Categories Manager
    $('customCategoriesManager').addEventListener('click', async (e) => {
      const addBtn = e.target.closest('[data-add-cat]');
      if (addBtn) {
        const key = addBtn.dataset.addCat;
        const input = $('customCategoriesManager').querySelector(`[data-cat-input="${key}"]`);
        let val = input ? input.value.trim() : '';
        if (!val) return;
        if (key === 'pairs') val = val.toUpperCase();
        state.customCategories[key] = state.customCategories[key] || [];
        if (!state.customCategories[key].includes(val)) {
          state.customCategories[key].push(val);
          await FXDB.saveCustomCategories(state.customCategories);
          renderCustomCategoriesManager();
          renderCategoryOptions();
          scheduleAutoSync();
          showToast(t('toastSaved'));
        }
        return;
      }
      const delBtn = e.target.closest('[data-del-cat]');
      if (delBtn) {
        const key = delBtn.dataset.delCat;
        const val = delBtn.dataset.val;
        state.customCategories[key] = (state.customCategories[key] || []).filter((v) => v !== val);
        await FXDB.saveCustomCategories(state.customCategories);
        renderCustomCategoriesManager();
        renderCategoryOptions();
        scheduleAutoSync();
      }
    });

    // Full Background & Theme Customizer
    $('themePresets').addEventListener('click', async (e) => {
      const btn = e.target.closest('[data-preset]');
      if (!btn) return;
      const p = THEME_PRESETS[btn.dataset.preset];
      if (!p) return;
      state.settings.theme = p.theme;
      state.settings.customTheme = Object.assign({}, state.settings.customTheme, {
        enabled: p.enabled,
        bg: p.bg,
        surface: p.surface,
        accent: p.accent,
        text: p.text
      });
      await FXDB.saveSettings(state.settings);
      applyTheme();
      scheduleAutoSync();
    });

    const colorPairs = [
      ['colorBgInput', 'bg'],
      ['colorSurfaceInput', 'surface'],
      ['colorAccentInput', 'accent'],
      ['colorTextInput', 'text']
    ];
    colorPairs.forEach(([inputId, key]) => {
      $(inputId).addEventListener('input', async (e) => {
        state.settings.customTheme.enabled = true;
        state.settings.customTheme[key] = e.target.value;
        await FXDB.saveSettings(state.settings);
        applyTheme();
      });
    });

    $('uploadWallpaperBtn').addEventListener('click', () => $('wallpaperInput').click());
    $('wallpaperInput').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const blob = await compressImageToBlob(file, 1440, 0.82);
        if (state.settings.customTheme.wallpaperMediaId) {
          await FXDB.deleteMedia(state.settings.customTheme.wallpaperMediaId);
        }
        const id = uid('wp');
        await FXDB.saveMedia({ id, type: 'wallpaper', name: 'wallpaper', mimeType: 'image/jpeg', blob });
        state.settings.customTheme.wallpaperMediaId = id;
        await FXDB.saveSettings(state.settings);
        applyTheme();
        showToast(t('toastSaved'));
      } catch (_err) {}
      e.target.value = '';
    });

    $('removeWallpaperBtn').addEventListener('click', async () => {
      if (state.settings.customTheme.wallpaperMediaId) {
        await FXDB.deleteMedia(state.settings.customTheme.wallpaperMediaId);
      }
      state.settings.customTheme.wallpaperMediaId = null;
      await FXDB.saveSettings(state.settings);
      applyTheme();
      showToast(t('toastDeleted'));
    });

    $('wallpaperOverlayRange').addEventListener('input', async (e) => {
      state.settings.customTheme.wallpaperOverlay = parseFloat(e.target.value);
      await FXDB.saveSettings(state.settings);
      $('wallpaperOverlay').style.opacity = e.target.value;
    });
    $('wallpaperBlurRange').addEventListener('input', async (e) => {
      state.settings.customTheme.wallpaperBlur = parseInt(e.target.value, 10);
      await FXDB.saveSettings(state.settings);
      $('wallpaperLayer').style.filter = `blur(${e.target.value}px)`;
    });

    $('resetThemeBtn').addEventListener('click', async () => {
      if (state.settings.customTheme.wallpaperMediaId) {
        await FXDB.deleteMedia(state.settings.customTheme.wallpaperMediaId);
      }
      state.settings.theme = 'dark';
      state.settings.customTheme = Object.assign({}, FXDB.DEFAULT_SETTINGS.customTheme);
      await FXDB.saveSettings(state.settings);
      applyTheme();
      showToast(t('toastSaved'));
    });

    // Backup & Sync
    $('exportJsonBtn').addEventListener('click', exportJsonBackup);
    $('importJsonBtn').addEventListener('click', () => $('importFileInput').click());
    $('importFileInput').addEventListener('change', (e) => {
      const f = e.target.files && e.target.files[0];
      if (f) importJsonBackup(f);
      e.target.value = '';
    });
    $('exportCsvBtn').addEventListener('click', exportCsv);

    $('saveSyncBtn').addEventListener('click', async () => {
      state.settings.syncUrl = $('syncUrlInput').value.trim();
      state.settings.autoSync = $('autoSyncCheckbox').checked;
      state.settings.syncMediaToDrive = $('syncMediaCheckbox').checked;
      await FXDB.saveSettings(state.settings);
      updateSyncStatusBadge();
      showToast(t('toastSettingsSaved'));
      if (state.settings.syncUrl && state.settings.autoSync && navigator.onLine) {
        syncPush(false);
      }
    });
    $('syncPushBtn').addEventListener('click', () => syncPush(false));
    $('syncPullBtn').addEventListener('click', syncPull);
    $('copyScriptBtn').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(APPS_SCRIPT_CODE);
        showToast(t('toastCopied'));
      } catch (_e) {
        const range = document.createRange();
        range.selectNodeContents($('appsScriptPreview'));
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
        document.execCommand('copy');
        showToast(t('toastCopied'));
      }
    });

    // Account settings
    $('saveAccountBtn').addEventListener('click', async () => {
      const bal = parseFloat($('startingBalanceInput').value);
      if (!isNaN(bal)) state.settings.startingBalance = bal;
      state.settings.currency = $('currencySelect').value;
      await FXDB.saveSettings(state.settings);
      renderAll();
      scheduleAutoSync();
      showToast(t('toastSettingsSaved'));
    });

    $('loadSampleBtn').addEventListener('click', async () => {
      await FXDB.saveTradesBulk(getSampleTrades());
      state.trades = await FXDB.getAllTrades();
      renderAll();
      scheduleAutoSync();
      showToast(t('toastSaved'));
    });

    $('clearAllBtn').addEventListener('click', async () => {
      if (!confirm(t('confirmClearAll'))) return;
      await FXDB.clearAllData();
      state.settings = Object.assign({}, FXDB.DEFAULT_SETTINGS);
      state.trades = [];
      state.funds = [];
      state.customSections = JSON.parse(JSON.stringify(FXDB.DEFAULT_SECTIONS));
      state.customCategories = JSON.parse(JSON.stringify(FXDB.DEFAULT_CATEGORIES));
      renderAll();
      showToast(t('toastDeleted'));
    });

    // Auto-sync immediately when internet returns
    window.addEventListener('online', () => {
      if (state.settings.syncUrl && state.settings.autoSync !== false && state.settings.syncPending) {
        syncPush(true);
      }
    });

    // PWA Install Prompt
    window.addEventListener('beforeinstallprompt', (e) => {
      e.preventDefault();
      state.deferredInstallPrompt = e;
      $('installBanner').classList.remove('hidden');
    });
    $('installBtn').addEventListener('click', async () => {
      if (!state.deferredInstallPrompt) return;
      state.deferredInstallPrompt.prompt();
      await state.deferredInstallPrompt.userChoice;
      state.deferredInstallPrompt = null;
      $('installBanner').classList.add('hidden');
    });

    $('tradeDialog').addEventListener('click', (e) => {
      if (e.target === $('tradeDialog')) closeTradeDialog();
    });
  }

  // =========================================================
  // v4 PRO UI CONTROLLERS
  // =========================================================
  function renderSessionClock() {
    if (!window.FXPRO) return;
    const { timeStr, sessions } = FXPRO.getLiveSessionsBST();
    const clk = $('bstClockText');
    const pills = $('sessionPills');
    if (clk) clk.textContent = timeStr;
    if (pills) {
      pills.innerHTML = sessions.map((s) => `
        <div class="session-pill ${s.open ? 'open' : ''}">
          <strong>${escapeHtml(s.name)}</strong>
          <span>${s.open ? escapeHtml(t('sessionOpen')) : escapeHtml(s.hours)}</span>
        </div>
      `).join('');
    }
  }

  function renderAccountSwitcher() {
    const sel = $('accountSelect');
    if (!sel) return;
    const active = getActiveAccount();
    sel.innerHTML = state.accounts.map((a) => `
      <option value="${escapeHtml(a.id)}" ${a.id === active.id ? 'selected' : ''}>
        ${escapeHtml(a.name)} (${escapeHtml(a.type)})
      </option>
    `).join('');
  }

  function renderAccountsList() {
    const el = $('accountsList');
    if (!el) return;
    el.innerHTML = state.accounts.map((a) => `
      <div class="fund-item">
        <div class="fund-item-left">
          <div class="fund-item-title">${escapeHtml(a.name)} · <span class="badge badge-tag">${escapeHtml(a.type)}</span></div>
          <div class="fund-item-sub">${escapeHtml(a.currency || '$')}${Number(a.startingBalance || 0).toLocaleString()}${a.dailyMaxLoss > 0 ? ` · Daily Limit: ${a.dailyMaxLoss}` : ''}</div>
        </div>
        <div class="fund-item-right">
          ${state.accounts.length > 1 ? `<button type="button" class="tiny-btn" data-del-acc="${escapeHtml(a.id)}">✕</button>` : ''}
        </div>
      </div>
    `).join('');
  }

  function renderPropProgressAndWarnings() {
    const acc = getActiveAccount() || {};
    const warnBanner = $('dailyWarningBanner');
    const warnText = $('dailyWarningText');
    const todayStr = new Date().toISOString().slice(0, 10);
    const todayTrades = getAccountTrades().filter((tr) => String(tr.date || '').slice(0, 10) === todayStr);
    const todayPnl = todayTrades.filter((tr) => tr.result !== 'OPEN').reduce((sum, tr) => sum + (Number(tr.pnl) || 0), 0);

    const warnings = [];
    if (Number(acc.dailyMaxLoss) > 0 && todayPnl <= -Math.abs(Number(acc.dailyMaxLoss))) {
      warnings.push(t('dailyLossWarning'));
    }
    if (Number(acc.maxTradesPerDay) > 0 && todayTrades.length >= Number(acc.maxTradesPerDay)) {
      warnings.push(t('maxTradesWarning'));
    }
    if (warnBanner && warnText) {
      if (warnings.length) {
        warnText.textContent = warnings.join(' ');
        warnBanner.classList.remove('hidden');
      } else {
        warnBanner.classList.add('hidden');
      }
    }

    const card = $('propProgressCard');
    const barsEl = $('propProgressBars');
    if (!card || !barsEl) return;
    const targetPct = Number(acc.profitTargetPct) || 0;
    const maxDDPct = Number(acc.maxOverallDDPct) || 0;
    if (acc.type !== 'Prop Firm' && targetPct <= 0 && maxDDPct <= 0) {
      card.classList.add('hidden');
      return;
    }

    const stats = computeStats();
    const startBal = Number(acc.startingBalance) || 1;
    const profitPct = ((stats.netPnl / startBal) * 100);
    const html = [];

    if (targetPct > 0) {
      const pct = Math.max(0, Math.min(100, (profitPct / targetPct) * 100));
      html.push(`
        <div class="prop-bar-item">
          <div class="prop-bar-head"><span>${escapeHtml(t('profitTargetPct'))}</span><strong class="tabular">${profitPct.toFixed(2)}% / ${targetPct}%</strong></div>
          <div class="prop-track"><div class="prop-fill" style="width:${pct}%; background:var(--win)"></div></div>
        </div>
      `);
    }
    if (maxDDPct > 0) {
      const pct = Math.max(0, Math.min(100, (stats.maxDDPct / maxDDPct) * 100));
      html.push(`
        <div class="prop-bar-item">
          <div class="prop-bar-head"><span>${escapeHtml(t('maxOverallDDPct'))}</span><strong class="tabular">${stats.maxDDPct.toFixed(2)}% / ${maxDDPct}%</strong></div>
          <div class="prop-track"><div class="prop-fill" style="width:${pct}%; background:${stats.maxDDPct >= maxDDPct * 0.8 ? 'var(--loss)' : 'var(--warn)'}"></div></div>
        </div>
      `);
    }
    barsEl.innerHTML = html.join('');
    card.classList.toggle('hidden', html.length === 0);
  }

  function populateAdvFilters() {
    const cats = state.customCategories || FXDB.DEFAULT_CATEGORIES;
    const pairSel = $('filterPairSelect');
    const sesSel = $('filterSessionSelect');
    const tagSel = $('filterTagSelect');
    if (pairSel) {
      const allPairs = Array.from(new Set([...(cats.pairs || []), ...getAccountTrades().map((tr) => tr.pair)]));
      pairSel.innerHTML = `<option value="">${escapeHtml(t('filterPair'))}</option>` + allPairs.map((p) => `<option value="${escapeHtml(p)}" ${state.filterPair === p ? 'selected' : ''}>${escapeHtml(p)}</option>`).join('');
    }
    if (sesSel) {
      sesSel.innerHTML = `<option value="">${escapeHtml(t('filterSession'))}</option>` + (cats.sessions || []).map((s) => `<option value="${escapeHtml(s)}" ${state.filterSession === s ? 'selected' : ''}>${escapeHtml(s)}</option>`).join('');
    }
    if (tagSel) {
      tagSel.innerHTML = `<option value="">${escapeHtml(t('filterTag'))}</option>` + (cats.tags || []).map((tg) => `<option value="${escapeHtml(tg)}" ${state.filterTag === tg ? 'selected' : ''}>${escapeHtml(tg)}</option>`).join('');
    }
  }

  function renderCalendarAndStreaks() {
    if (!window.FXPRO) return;
    const accTrades = getAccountTrades();
    const { bestWinStreak, bestLossStreak, bestTrade, worstTrade } = FXPRO.computeStreaksAndExtremes(accTrades);
    if ($('statWinStreak')) $('statWinStreak').textContent = String(bestWinStreak);
    if ($('statLossStreak')) $('statLossStreak').textContent = String(bestLossStreak);
    if ($('statBestTrade')) $('statBestTrade').textContent = bestTrade ? formatMoney(bestTrade.pnl, true) : formatMoney(0);
    if ($('statWorstTrade')) $('statWorstTrade').textContent = worstTrade ? formatMoney(worstTrade.pnl, true) : formatMoney(0);

    const grid = $('pnlCalendarGrid');
    const label = $('calMonthLabel');
    if (!grid || !label) return;
    const dLabel = new Date(state.calYear, state.calMonth, 1).toLocaleDateString(
      state.settings.lang === 'bn' ? 'bn-BD' : 'en-US',
      { month: 'long', year: 'numeric' }
    );
    label.textContent = dLabel;

    const dows = ['S', 'M', 'T', 'W', 'T', 'F', 'S'];
    const { firstWeekday, daysInMonth, byDay } = FXPRO.buildMonthCalendar(accTrades, state.calYear, state.calMonth);
    const cells = dows.map((d) => `<div class="cal-dow">${d}</div>`);
    for (let i = 0; i < firstWeekday; i++) cells.push(`<div class="cal-cell empty"></div>`);
    for (let day = 1; day <= daysInMonth; day++) {
      const info = byDay.get(day);
      if (!info) {
        cells.push(`<div class="cal-cell"><span class="cal-day-num">${day}</span></div>`);
      } else {
        const cls = info.pnl > 0 ? 'win' : info.pnl < 0 ? 'loss' : 'be';
        const shortPnl = state.settings.hideBalances ? '••' : (info.pnl > 0 ? `+${Math.round(info.pnl)}` : `${Math.round(info.pnl)}`);
        cells.push(`<div class="cal-cell ${cls}" data-cal-day="${day}"><span class="cal-day-num">${day}</span><span class="cal-pnl tabular">${escapeHtml(shortPnl)}</span></div>`);
      }
    }
    grid.innerHTML = cells.join('');
  }

  function updateLotCalcUI() {
    if (!window.FXPRO) return;
    const res = FXPRO.calculateLotSize({
      balance: $('calcBalanceInput').value,
      riskPct: $('calcRiskInput').value,
      slPips: $('calcSlInput').value,
      pair: $('calcPairInput').value
    });
    $('calcLotResult').textContent = res.lot.toFixed(2);
    $('calcRiskAmount').textContent = formatMoney(res.riskAmount);
    $('calcPipValue').textContent = formatMoney(res.pipValue);
  }

  function renderScanPreview() {
    const list = $('scanPreviewList');
    const confirmBtn = $('confirmImportTradesBtn');
    if (!state.scannedTrades.length) {
      list.innerHTML = '';
      confirmBtn.classList.add('hidden');
      return;
    }
    list.innerHTML = state.scannedTrades.map((tr, i) => `
      <label class="scan-preview-item">
        <input type="checkbox" checked data-scan-idx="${i}">
        <div class="scan-preview-info">
          <strong>${escapeHtml(tr.pair)}</strong> <span class="badge ${tr.direction === 'SELL' ? 'badge-sell' : 'badge-buy'}">${escapeHtml(tr.direction)}</span>
          <div class="meta-line" style="margin:2px 0 0">${escapeHtml(tr.lotSize ? `Lot ${tr.lotSize} · ` : '')}${escapeHtml(String(tr.date).slice(0, 10))}</div>
        </div>
        <strong class="tabular ${tr.pnl >= 0 ? 'text-pos' : 'text-neg'}">${escapeHtml(formatMoney(tr.pnl, true))}</strong>
      </label>
    `).join('');
    confirmBtn.classList.remove('hidden');
  }

  function renderPrivacyUI() {
    const hideCb = $('hideBalanceCheckbox');
    if (hideCb) hideCb.checked = !!state.settings.hideBalances;
    const disableBtn = $('disablePinBtn');
    if (disableBtn) disableBtn.classList.toggle('hidden', !state.settings.pinHash);
    const geminiInput = $('geminiKeyInput');
    if (geminiInput) geminiInput.value = state.settings.geminiApiKey || '';
  }

  function renderProWidgets() {
    renderAccountSwitcher();
    renderAccountsList();
    renderSessionClock();
    renderPropProgressAndWarnings();
    populateAdvFilters();
    renderCalendarAndStreaks();
    renderPrivacyUI();
  }

  function updatePinDotsUI() {
    const dots = $('pinDots').querySelectorAll('.pin-dot');
    dots.forEach((d, i) => d.classList.toggle('filled', i < state.pinBuffer.length));
  }

  function bindProEvents() {
    // Privacy Eye Toggle
    $('privacyToggleBtn').addEventListener('click', async () => {
      state.settings.hideBalances = !state.settings.hideBalances;
      await FXDB.saveSettings(state.settings);
      renderAll();
    });
    $('hideBalanceCheckbox').addEventListener('change', async (e) => {
      state.settings.hideBalances = e.target.checked;
      await FXDB.saveSettings(state.settings);
      renderAll();
    });

    // Multi-Account switcher & manager
    $('accountSelect').addEventListener('change', async (e) => {
      state.settings.activeAccountId = e.target.value;
      await FXDB.saveSettings(state.settings);
      renderAll();
    });
    $('openAccountMgrBtn').addEventListener('click', () => {
      renderAccountsList();
      $('accountDialog').showModal();
    });
    $('closeAccountDialogBtn').addEventListener('click', () => $('accountDialog').close());
    $('accountForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const name = $('accNameInput').value.trim();
      if (!name) return;
      const newAcc = {
        id: uid('acc'),
        name,
        type: $('accTypeSelect').value,
        startingBalance: parseFloat($('accBalanceInput').value) || 0,
        currency: $('accCurrencySelect').value,
        dailyMaxLoss: parseFloat($('accDailyLossInput').value) || 0,
        maxTradesPerDay: parseInt($('accMaxTradesInput').value, 10) || 0,
        profitTargetPct: parseFloat($('accProfitTargetInput').value) || 0,
        maxOverallDDPct: parseFloat($('accMaxDDInput').value) || 0
      };
      state.accounts.push(newAcc);
      state.settings.activeAccountId = newAcc.id;
      await FXDB.saveAccounts(state.accounts);
      await FXDB.saveSettings(state.settings);
      $('accNameInput').value = '';
      renderAll();
      showToast(t('toastSaved'));
    });
    $('accountsList').addEventListener('click', async (e) => {
      const btn = e.target.closest('[data-del-acc]');
      if (!btn || state.accounts.length <= 1) return;
      if (!confirm(t('confirmDelete'))) return;
      const delId = btn.dataset.delAcc;
      state.accounts = state.accounts.filter((a) => a.id !== delId);
      if (state.settings.activeAccountId === delId) state.settings.activeAccountId = state.accounts[0].id;
      await FXDB.saveAccounts(state.accounts);
      await FXDB.saveSettings(state.settings);
      renderAll();
      showToast(t('toastDeleted'));
    });

    // Lot Size Calculator
    $('openLotCalcBtn').addEventListener('click', () => {
      const stats = computeStats();
      $('calcBalanceInput').value = Math.max(0, stats.balance).toFixed(2);
      updateLotCalcUI();
      $('lotCalcDialog').showModal();
    });
    $('closeLotCalcBtn').addEventListener('click', () => $('lotCalcDialog').close());
    ['calcBalanceInput', 'calcPairInput', 'calcRiskInput', 'calcSlInput'].forEach((id) => {
      $(id).addEventListener('input', updateLotCalcUI);
    });
    $('useLotInTradeBtn').addEventListener('click', () => {
      const lot = $('calcLotResult').textContent;
      const pair = $('calcPairInput').value.trim().toUpperCase();
      $('lotCalcDialog').close();
      openTradeDialog(null);
      $('lotInput').value = lot;
      if (pair) $('pairInput').value = pair;
    });

    // Screenshot / CSV Auto-Import
    let scanMode = 'ai';
    $('openScanImportBtn').addEventListener('click', () => {
      $('geminiKeyInput').value = state.settings.geminiApiKey || '';
      $('scanStatusMsg').classList.add('hidden');
      renderScanPreview();
      $('scanImportDialog').showModal();
    });
    $('closeScanImportBtn').addEventListener('click', () => $('scanImportDialog').close());
    $('geminiKeyInput').addEventListener('change', async (e) => {
      state.settings.geminiApiKey = e.target.value.trim();
      await FXDB.saveSettings(state.settings);
    });
    $('scanAiBtn').addEventListener('click', () => {
      const key = $('geminiKeyInput').value.trim();
      if (!key) {
        showToast('Please enter a free Gemini API key first (or use Offline OCR).');
        $('geminiKeyInput').focus();
        return;
      }
      state.settings.geminiApiKey = key;
      FXDB.saveSettings(state.settings);
      scanMode = 'ai';
      $('scanImageInput').click();
    });
    $('scanOcrBtn').addEventListener('click', () => {
      scanMode = 'ocr';
      $('scanImageInput').click();
    });
    $('importCsvFileBtn').addEventListener('click', () => $('scanCsvInput').click());

    $('scanImageInput').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      e.target.value = '';
      if (!file) return;
      const status = $('scanStatusMsg');
      status.textContent = t('scanningText');
      status.classList.remove('hidden');
      try {
        state.scannedTrades = scanMode === 'ai'
          ? await FXPRO.scanWithGeminiAI(file, state.settings.geminiApiKey)
          : await FXPRO.scanWithOfflineOCR(file);
        if (!state.scannedTrades.length) {
          status.textContent = t('noTradesFoundScan');
        } else {
          status.textContent = `Found ${state.scannedTrades.length} trade(s). Review & tap Import.`;
        }
        renderScanPreview();
      } catch (err) {
        status.textContent = 'Scan error: ' + (err && err.message ? err.message : 'Failed');
      }
    });

    $('scanCsvInput').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      e.target.value = '';
      if (!file) return;
      const text = await file.text();
      state.scannedTrades = FXPRO.parseCSVTrades(text);
      const status = $('scanStatusMsg');
      status.textContent = state.scannedTrades.length
        ? `Found ${state.scannedTrades.length} trade(s) in CSV.`
        : t('noTradesFoundScan');
      status.classList.remove('hidden');
      renderScanPreview();
    });

    $('confirmImportTradesBtn').addEventListener('click', async () => {
      const accId = (getActiveAccount() || {}).id || 'acc_default';
      const checks = Array.from($('scanPreviewList').querySelectorAll('input[type="checkbox"]:checked'));
      const toAdd = checks.map((cb) => {
        const raw = state.scannedTrades[Number(cb.dataset.scanIdx)];
        if (!raw) return null;
        return {
          id: uid('tr'),
          accountId: accId,
          pair: raw.pair,
          direction: raw.direction,
          lotSize: raw.lotSize,
          entryPrice: raw.entryPrice,
          stopLoss: '',
          takeProfit: '',
          exitPrice: raw.exitPrice,
          result: raw.result,
          pnl: raw.pnl,
          pips: '',
          rr: '',
          session: 'London',
          strategy: 'Imported',
          emotion: 'Disciplined',
          tag: '',
          notes: raw.notes || '',
          date: raw.date,
          media: [],
          updatedAt: new Date().toISOString()
        };
      }).filter(Boolean);

      if (toAdd.length) {
        await FXDB.saveTradesBulk(toAdd);
        state.trades = await FXDB.getAllTrades();
        state.scannedTrades = [];
        $('scanImportDialog').close();
        renderAll();
        scheduleAutoSync();
        showToast(`${t('toastImportDone')} ${toAdd.length}`);
      }
    });

    // Advanced Journal Filters
    $('filterPairSelect').addEventListener('change', (e) => { state.filterPair = e.target.value; renderJournal(); });
    $('filterSessionSelect').addEventListener('change', (e) => { state.filterSession = e.target.value; renderJournal(); });
    $('filterTagSelect').addEventListener('change', (e) => { state.filterTag = e.target.value; renderJournal(); });
    $('filterMonthInput').addEventListener('change', (e) => { state.filterMonth = e.target.value; renderJournal(); });

    // Monthly Calendar Navigation & Print Report
    $('calPrevBtn').addEventListener('click', () => {
      state.calMonth--;
      if (state.calMonth < 0) { state.calMonth = 11; state.calYear--; }
      renderCalendarAndStreaks();
    });
    $('calNextBtn').addEventListener('click', () => {
      state.calMonth++;
      if (state.calMonth > 11) { state.calMonth = 0; state.calYear++; }
      renderCalendarAndStreaks();
    });
    $('printReportBtn').addEventListener('click', () => window.print());

    // 4-Digit PIN Lock Setup & Unlock Pad
    $('enablePinBtn').addEventListener('click', async () => {
      const pin = $('pinSetupInput').value.trim();
      if (!/^\d{4}$/.test(pin)) {
        showToast('Enter exactly 4 digits');
        return;
      }
      state.settings.pinHash = await FXPRO.hashPin(pin);
      await FXDB.saveSettings(state.settings);
      $('pinSetupInput').value = '';
      renderPrivacyUI();
      showToast('PIN Lock enabled');
    });
    $('disablePinBtn').addEventListener('click', async () => {
      state.settings.pinHash = '';
      await FXDB.saveSettings(state.settings);
      renderPrivacyUI();
      showToast('PIN Lock disabled');
    });
    $('pinPad').addEventListener('click', async (e) => {
      const btn = e.target.closest('[data-pin]');
      if (!btn) return;
      const key = btn.dataset.pin;
      $('pinError').textContent = '';
      if (key === 'clear') state.pinBuffer = '';
      else if (key === 'back') state.pinBuffer = state.pinBuffer.slice(0, -1);
      else if (state.pinBuffer.length < 4) state.pinBuffer += key;
      updatePinDotsUI();

      if (state.pinBuffer.length === 4) {
        const entered = await FXPRO.hashPin(state.pinBuffer);
        if (entered === state.settings.pinHash) {
          $('pinLockOverlay').classList.add('hidden');
          state.pinBuffer = '';
          updatePinDotsUI();
        } else {
          $('pinError').textContent = t('wrongPin');
          state.pinBuffer = '';
          setTimeout(updatePinDotsUI, 250);
        }
      }
    });

    // Live BST session clock tick every 30s
    setInterval(renderSessionClock, 30000);
  }

  async function init() {
    // Initialize safe defaults immediately so UI is never blocked or null
    state.accounts = JSON.parse(JSON.stringify(FXDB.DEFAULT_ACCOUNTS));
    state.customCategories = JSON.parse(JSON.stringify(FXDB.DEFAULT_CATEGORIES));
    state.customSections = JSON.parse(JSON.stringify(FXDB.DEFAULT_SECTIONS));

    // Bind ALL navigation and button listeners FIRST so taps always work immediately
    try {
      bindEvents();
      bindProEvents();
    } catch (err) {
      console.error('bindEvents error:', err);
    }

    // Load persisted data safely (won't hang even if IndexedDB v1->v2 upgrade is blocked)
    try { state.settings = await FXDB.getSettings(); } catch (_e) {}
    try { state.trades = await FXDB.getAllTrades(); } catch (_e) {}
    try { state.funds = typeof FXDB.getFunds === 'function' ? await FXDB.getFunds() : []; } catch (_e) {}
    try { state.accounts = typeof FXDB.getAccounts === 'function' ? await FXDB.getAccounts() : state.accounts; } catch (_e) {}
    try { state.customCategories = typeof FXDB.getCustomCategories === 'function' ? await FXDB.getCustomCategories() : state.customCategories; } catch (_e) {}
    try { state.customSections = typeof FXDB.getCustomSections === 'function' ? await FXDB.getCustomSections() : state.customSections; } catch (_e) {}

    // Show PIN Lock screen if enabled
    if (state.settings.pinHash) {
      $('pinLockOverlay').classList.remove('hidden');
    }

    try {
      renderAll();
    } catch (err) {
      console.error('renderAll error:', err);
      showToast('Error: ' + (err && err.message ? err.message : 'UI render failed'));
    }

    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js?v=4')
        .then((reg) => { if (reg && typeof reg.update === 'function') reg.update().catch(() => {}); })
        .catch(() => {});
    }

    // Flush any pending offline sync on startup
    if (state.settings.syncUrl && state.settings.autoSync !== false && state.settings.syncPending && navigator.onLine) {
      syncPush(true);
    }
  }

  init();
})();
