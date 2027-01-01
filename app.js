/**
 * FX Journal — Offline-First Mobile Forex Trading Journal PWA
 * Zero dependencies, IndexedDB persistence, bilingual (BN/EN), JSON/CSV backup,
 * and free Google Sheets cloud sync.
 */
(function () {
  const state = {
    trades: [],
    settings: Object.assign({}, FXDB.DEFAULT_SETTINGS),
    activeView: 'dashboard',
    resultFilter: 'ALL',
    searchQuery: '',
    editingId: null,
    formDirection: 'BUY',
    formResult: 'WIN',
    formScreenshot: null,
    deferredInstallPrompt: null
  };

  const APPS_SCRIPT_CODE = `const SHEET_NAME = 'FX_Journal_Trades';

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'id', 'date', 'pair', 'direction', 'lotSize',
      'entryPrice', 'stopLoss', 'takeProfit', 'exitPrice',
      'result', 'pnl', 'pips', 'rr', 'session',
      'strategy', 'emotion', 'notes', 'updatedAt'
    ]);
    sheet.getRange(1, 1, 1, 18).setFontWeight('bold');
  }
  return sheet;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return jsonResponse({ ok: true, trades: [] });
  const headers = rows[0];
  const trades = rows.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
  return jsonResponse({ ok: true, trades });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const trades = Array.isArray(body.trades) ? body.trades : [];
    const sheet = getSheet();
    sheet.clearContents();
    const headers = [
      'id', 'date', 'pair', 'direction', 'lotSize',
      'entryPrice', 'stopLoss', 'takeProfit', 'exitPrice',
      'result', 'pnl', 'pips', 'rr', 'session',
      'strategy', 'emotion', 'notes', 'updatedAt'
    ];
    const data = [headers];
    trades.forEach((t) => {
      data.push(headers.map((h) => (t[h] === undefined || t[h] === null ? '' : t[h])));
    });
    sheet.getRange(1, 1, data.length, headers.length).setValues(data);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return jsonResponse({ ok: true, count: trades.length });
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
    const num = Number(val) || 0;
    const cur = state.settings.currency || '$';
    const abs = Math.abs(num).toLocaleString(undefined, {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
    if (num < 0) return `-${cur}${abs}`;
    if (showSign && num > 0) return `+${cur}${abs}`;
    return `${cur}${abs}`;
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

  function uid() {
    return `tr_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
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

  // Apply Language & Theme
  function applyI18n() {
    document.documentElement.lang = state.settings.lang;
    document.querySelectorAll('[data-i18n]').forEach((el) => {
      const key = el.getAttribute('data-i18n');
      el.textContent = t(key);
    });
    document.querySelectorAll('[data-i18n-placeholder]').forEach((el) => {
      const key = el.getAttribute('data-i18n-placeholder');
      el.setAttribute('placeholder', t(key));
    });
    $('langToggleBtn').textContent = state.settings.lang === 'bn' ? 'EN' : 'বাং';
  }

  function applyTheme() {
    const theme = state.settings.theme === 'light' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', theme);
    const meta = $('themeColorMeta');
    if (meta) meta.setAttribute('content', theme === 'light' ? '#f3f6fa' : '#0b1117');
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

  // Sort trades newest first for display
  function getSortedTrades(asc = false) {
    return [...state.trades].sort((a, b) => {
      const da = new Date(a.date || 0).getTime();
      const db = new Date(b.date || 0).getTime();
      return asc ? da - db : db - da;
    });
  }

  // Compute Core Metrics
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

    const startBal = Number(state.settings.startingBalance) || 0;
    let equity = startBal;
    let peak = startBal;
    let maxDDPct = 0;
    const equityPoints = [startBal];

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
      balance: startBal + netPnl,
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

  function renderTradeItemHtml(tr) {
    const dirClass = tr.direction === 'SELL' ? 'badge-sell' : 'badge-buy';
    let pnlClass = 'neutral';
    let resBadge = '';
    if (tr.result === 'WIN') {
      pnlClass = 'pos';
    } else if (tr.result === 'LOSS') {
      pnlClass = 'neg';
    } else if (tr.result === 'BE') {
      resBadge = `<span class="badge badge-be">BE</span>`;
    } else if (tr.result === 'OPEN') {
      resBadge = `<span class="badge badge-open">${escapeHtml(t('open'))}</span>`;
    }

    const pnlText = tr.result === 'OPEN' ? t('open') : formatMoney(tr.pnl, true);
    const pipsVal = tr.pips !== '' && tr.pips !== null && tr.pips !== undefined ? `${Number(tr.pips) > 0 ? '+' : ''}${tr.pips} pips` : '';
    const subParts = [formatDateShort(tr.date)];
    if (tr.session) subParts.push(tr.session);
    if (tr.strategy) subParts.push(tr.strategy);

    return `
      <button type="button" class="trade-item" data-trade-id="${escapeHtml(tr.id)}">
        <div class="trade-left">
          <div class="trade-top">
            <span class="trade-pair">${escapeHtml(tr.pair)}</span>
            <span class="badge ${dirClass}">${escapeHtml(tr.direction)}</span>
            ${resBadge}
            ${tr.rr ? `<span class="badge badge-tag tabular">1:${escapeHtml(tr.rr)}</span>` : ''}
            ${tr.screenshot ? `<span class="badge badge-tag" aria-label="Has screenshot">IMG</span>` : ''}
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

  function renderDashboard() {
    const s = computeStats();
    const netEl = $('statNetPnl');
    netEl.textContent = formatMoney(s.netPnl, true);
    netEl.className = `hero-value tabular ${s.netPnl > 0 ? 'pos' : s.netPnl < 0 ? 'neg' : ''}`;

    $('statBalance').textContent = formatMoney(s.balance);
    $('statWinRate').textContent = `${s.winRate.toFixed(1)}%`;
    $('statWinRate').className = `stat-val tabular ${s.winRate >= 50 ? 'pos' : s.totalClosed > 0 ? 'neg' : ''}`;

    $('statProfitFactor').textContent = s.profitFactor === Infinity ? '∞' : s.profitFactor.toFixed(2);
    $('statTotalTrades').textContent = String(s.totalTrades);
    $('statAvgRR').textContent = s.avgRR > 0 ? `1:${s.avgRR.toFixed(2)}` : '0.00';
    $('statDrawdown').textContent = `DD: ${s.maxDDPct.toFixed(1)}%`;

    renderEquityChart(s.equityPoints);

    // Split bar
    const total = s.wins + s.losses + s.bes;
    if (total > 0) {
      const wp = (s.wins / total) * 100;
      const lp = (s.losses / total) * 100;
      const bp = (s.bes / total) * 100;
      $('splitBar').innerHTML = `
        <div class="split-seg-win" style="width:${wp}%"></div>
        <div class="split-seg-loss" style="width:${lp}%"></div>
        <div class="split-seg-be" style="width:${bp}%"></div>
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

    // Backup reminder if >= 5 trades and never backed up or > 7 days ago
    const lastB = state.settings.lastBackupAt ? new Date(state.settings.lastBackupAt).getTime() : 0;
    const sevenDays = 7 * 24 * 60 * 60 * 1000;
    const needsBackup = state.trades.length >= 5 && (!lastB || Date.now() - lastB > sevenDays);
    $('backupReminderBanner').classList.toggle('hidden', !needsBackup);

    // Recent trades (up to 5)
    const recent = getSortedTrades(false).slice(0, 5);
    const listEl = $('recentTradesList');
    if (recent.length === 0) {
      listEl.innerHTML = `
        <div class="empty-state">
          <h3>${escapeHtml(t('noTradesTitle'))}</h3>
          <p>${escapeHtml(t('noTradesSub'))}</p>
        </div>
      `;
    } else {
      listEl.innerHTML = recent.map(renderTradeItemHtml).join('');
    }
  }

  function renderJournal() {
    const q = state.searchQuery.trim().toLowerCase();
    const filtered = getSortedTrades(false).filter((tr) => {
      if (state.resultFilter !== 'ALL' && tr.result !== state.resultFilter) return false;
      if (!q) return true;
      const hay = `${tr.pair} ${tr.strategy} ${tr.session} ${tr.emotion} ${tr.notes} ${tr.direction}`.toLowerCase();
      return hay.includes(q);
    });

    const listEl = $('journalTradesList');
    if (filtered.length === 0) {
      listEl.innerHTML = `
        <div class="empty-state">
          <h3>${escapeHtml(t('noTradesTitle'))}</h3>
          <p>${escapeHtml(t('noTradesSub'))}</p>
        </div>
      `;
    } else {
      listEl.innerHTML = filtered.map(renderTradeItemHtml).join('');
    }
  }

  function renderBreakdown(containerId, field) {
    const el = $(containerId);
    const closed = state.trades.filter((tr) => tr.result !== 'OPEN');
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
  }

  function renderSettings() {
    $('startingBalanceInput').value = state.settings.startingBalance ?? 1000;
    $('currencySelect').value = state.settings.currency || '$';
    $('syncUrlInput').value = state.settings.syncUrl || '';
    $('autoSyncCheckbox').checked = !!state.settings.autoSync;
    $('lastBackupLabel').textContent = state.settings.lastBackupAt ? formatDateShort(state.settings.lastBackupAt) : t('never');
    $('lastSyncLabel').textContent = state.settings.lastSyncAt ? formatDateShort(state.settings.lastSyncAt) : t('never');
    $('appsScriptPreview').textContent = APPS_SCRIPT_CODE;
  }

  function renderAll() {
    applyI18n();
    applyTheme();
    renderDashboard();
    renderJournal();
    renderAnalytics();
    renderSettings();
  }

  // Trade Modal helpers
  function setDirectionUI(dir) {
    state.formDirection = dir;
    $('directionGroup').querySelectorAll('.seg-btn').forEach((btn) => {
      btn.classList.remove('active-buy', 'active-sell');
      if (btn.dataset.val === dir) {
        btn.classList.add(dir === 'BUY' ? 'active-buy' : 'active-sell');
      }
    });
  }

  function setResultUI(res) {
    state.formResult = res;
    $('resultGroup').querySelectorAll('.seg-btn').forEach((btn) => {
      btn.classList.remove('active-win', 'active-loss', 'active-be', 'active-open');
      if (btn.dataset.val === res) {
        btn.classList.add(`active-${res.toLowerCase()}`);
      }
    });
  }

  function updateScreenshotUI(dataUrl) {
    state.formScreenshot = dataUrl || null;
    if (dataUrl) {
      $('screenshotPreviewImg').src = dataUrl;
      $('screenshotPreviewWrap').classList.remove('hidden');
      $('removeScreenshotBtn').classList.remove('hidden');
    } else {
      $('screenshotPreviewImg').removeAttribute('src');
      $('screenshotPreviewWrap').classList.add('hidden');
      $('removeScreenshotBtn').classList.add('hidden');
    }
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
      if (pips !== null && !$('pipsInput').matches(':focus')) {
        $('pipsInput').value = pips;
      }
    } else {
      $('autoCalcBar').classList.add('hidden');
    }
  }

  function openTradeDialog(trade = null) {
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
    $('sessionSelect').value = (trade && trade.session) || 'London';
    $('strategyInput').value = (trade && trade.strategy) || '';
    $('emotionSelect').value = (trade && trade.emotion) || 'Disciplined';
    $('notesInput').value = (trade && trade.notes) || '';

    setDirectionUI((trade && trade.direction) || 'BUY');
    setResultUI((trade && trade.result) || 'WIN');
    updateScreenshotUI(trade ? trade.screenshot : null);
    updateAutoCalc();

    const dlg = $('tradeDialog');
    if (typeof dlg.showModal === 'function') dlg.showModal();
    else dlg.setAttribute('open', '');
  }

  function closeTradeDialog() {
    const dlg = $('tradeDialog');
    if (typeof dlg.close === 'function') dlg.close();
    else dlg.removeAttribute('open');
  }

  // Compress image so IndexedDB & JSON backups stay compact
  function compressImage(file, maxWidth = 960, quality = 0.72) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const img = new Image();
        img.onload = () => {
          const ratio = Math.min(1, maxWidth / img.width);
          const canvas = document.createElement('canvas');
          canvas.width = Math.round(img.width * ratio);
          canvas.height = Math.round(img.height * ratio);
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          resolve(canvas.toDataURL('image/jpeg', quality));
        };
        img.onerror = reject;
        img.src = e.target.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  // Download helper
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
      version: 1,
      exportedAt: new Date().toISOString(),
      settings: state.settings,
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
      const text = await file.text();
      const parsed = JSON.parse(text);
      const incoming = Array.isArray(parsed) ? parsed : (Array.isArray(parsed.trades) ? parsed.trades : null);
      if (!incoming) throw new Error('Invalid format');

      const validTrades = incoming.filter((tr) => tr && tr.id && tr.pair);
      await FXDB.saveTradesBulk(validTrades);
      if (parsed.settings && typeof parsed.settings === 'object') {
        state.settings = Object.assign({}, state.settings, {
          startingBalance: parsed.settings.startingBalance ?? state.settings.startingBalance,
          currency: parsed.settings.currency || state.settings.currency
        });
        await FXDB.saveSettings(state.settings);
      }
      state.trades = await FXDB.getAllTrades();
      renderAll();
      showToast(`${t('toastImportDone')} ${validTrades.length}`);
    } catch (_e) {
      showToast(t('toastImportError'));
    }
  }

  function exportCsv() {
    const today = new Date().toISOString().slice(0, 10);
    const headers = ['Date', 'Pair', 'Direction', 'Lot', 'Entry', 'SL', 'TP', 'Exit', 'Result', 'PnL', 'Pips', 'RR', 'Session', 'Strategy', 'Emotion', 'Notes'];
    const esc = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const rows = [headers.join(',')];
    getSortedTrades(true).forEach((tr) => {
      rows.push([
        tr.date, tr.pair, tr.direction, tr.lotSize, tr.entryPrice, tr.stopLoss,
        tr.takeProfit, tr.exitPrice, tr.result, tr.pnl, tr.pips, tr.rr,
        tr.session, tr.strategy, tr.emotion, tr.notes
      ].map(esc).join(','));
    });
    downloadFile(rows.join('\n'), `fx-journal-${today}.csv`, 'text/csv;charset=utf-8;');
    showToast(t('toastCsvDone'));
  }

  // Free Google Sheets Apps Script Cloud Sync
  async function syncPush(silent = false) {
    const url = (state.settings.syncUrl || '').trim();
    if (!url) {
      if (!silent) showToast(t('toastNoUrl'));
      return false;
    }
    try {
      // Strip screenshots so Google Sheets payload stays fast and small
      const lightTrades = state.trades.map(({ screenshot, ...rest }) => rest);
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ trades: lightTrades })
      });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      state.settings.lastSyncAt = new Date().toISOString();
      await FXDB.saveSettings(state.settings);
      renderSettings();
      if (!silent) showToast(t('toastSyncPushOk'));
      return true;
    } catch (_e) {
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
      const incoming = data.trades.filter((tr) => tr && tr.id && tr.pair).map((tr) => ({
        ...tr,
        pnl: Number(tr.pnl) || 0,
        lotSize: tr.lotSize === '' ? '' : Number(tr.lotSize)
      }));
      // Preserve local screenshots when merging cloud records
      const localShots = new Map(state.trades.filter((tr) => tr.screenshot).map((tr) => [tr.id, tr.screenshot]));
      const merged = incoming.map((tr) => ({
        ...tr,
        screenshot: localShots.get(tr.id) || null
      }));
      await FXDB.saveTradesBulk(merged);
      state.trades = await FXDB.getAllTrades();
      state.settings.lastSyncAt = new Date().toISOString();
      await FXDB.saveSettings(state.settings);
      renderAll();
      showToast(`${t('toastSyncPullOk')} ${merged.length}`);
    } catch (_e) {
      showToast(t('toastSyncFail'));
    }
  }

  function getSampleTrades() {
    const now = Date.now();
    const day = 86400000;
    return [
      {
        id: 'sample_1',
        date: new Date(now - 9 * day).toISOString().slice(0, 16),
        pair: 'EURUSD',
        direction: 'BUY',
        lotSize: 0.2,
        entryPrice: 1.0825,
        stopLoss: 1.0805,
        takeProfit: 1.0875,
        exitPrice: 1.0875,
        result: 'WIN',
        pnl: 100,
        pips: 50,
        rr: 2.5,
        session: 'London',
        strategy: 'Order Block',
        emotion: 'Disciplined',
        notes: 'Clean London sweep of Asian low before rallying to target.',
        updatedAt: new Date(now - 9 * day).toISOString()
      },
      {
        id: 'sample_2',
        date: new Date(now - 6 * day).toISOString().slice(0, 16),
        pair: 'XAUUSD',
        direction: 'SELL',
        lotSize: 0.05,
        entryPrice: 2354.0,
        stopLoss: 2362.0,
        takeProfit: 2338.0,
        exitPrice: 2362.0,
        result: 'LOSS',
        pnl: -40,
        pips: -80,
        rr: 2.0,
        session: 'New York',
        strategy: 'Breakout',
        emotion: 'FOMO',
        notes: 'Entered too early before candle close confirmation.',
        updatedAt: new Date(now - 6 * day).toISOString()
      },
      {
        id: 'sample_3',
        date: new Date(now - 3 * day).toISOString().slice(0, 16),
        pair: 'GBPUSD',
        direction: 'BUY',
        lotSize: 0.25,
        entryPrice: 1.2680,
        stopLoss: 1.2660,
        takeProfit: 1.2730,
        exitPrice: 1.2720,
        result: 'WIN',
        pnl: 100,
        pips: 40,
        rr: 2.0,
        session: 'Overlap',
        strategy: 'Pullback',
        emotion: 'Confident',
        notes: 'Followed HTF bullish structure and trailed stop safely.',
        updatedAt: new Date(now - 3 * day).toISOString()
      },
      {
        id: 'sample_4',
        date: new Date(now - 1 * day).toISOString().slice(0, 16),
        pair: 'USDJPY',
        direction: 'BUY',
        lotSize: 0.15,
        entryPrice: 155.20,
        stopLoss: 154.90,
        takeProfit: 155.90,
        exitPrice: 155.20,
        result: 'BE',
        pnl: 0,
        pips: 0,
        rr: 2.33,
        session: 'Asian',
        strategy: 'Support/Resistance',
        emotion: 'Disciplined',
        notes: 'Moved SL to breakeven before news; protected capital.',
        updatedAt: new Date(now - 1 * day).toISOString()
      }
    ];
  }

  // Event Wiring
  function bindEvents() {
    // Bottom nav
    document.querySelectorAll('.nav-item').forEach((btn) => {
      btn.addEventListener('click', () => switchView(btn.dataset.view));
    });
    $('seeAllBtn').addEventListener('click', () => switchView('journal'));
    $('fabAddBtn').addEventListener('click', () => openTradeDialog(null));
    $('closeTradeDialogBtn').addEventListener('click', closeTradeDialog);
    $('quickBackupBtn').addEventListener('click', exportJsonBackup);

    // Header toggles
    $('langToggleBtn').addEventListener('click', async () => {
      state.settings.lang = state.settings.lang === 'bn' ? 'en' : 'bn';
      await FXDB.saveSettings(state.settings);
      renderAll();
    });
    $('themeToggleBtn').addEventListener('click', async () => {
      state.settings.theme = state.settings.theme === 'dark' ? 'light' : 'dark';
      await FXDB.saveSettings(state.settings);
      applyTheme();
    });

    // Trade item delegation
    ['recentTradesList', 'journalTradesList'].forEach((listId) => {
      $(listId).addEventListener('click', (e) => {
        const card = e.target.closest('.trade-item');
        if (!card) return;
        const id = card.dataset.tradeId;
        const trade = state.trades.find((tr) => tr.id === id);
        if (trade) openTradeDialog(trade);
      });
    });

    // Search & filters
    $('searchInput').addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      renderJournal();
    });
    $('resultFilters').addEventListener('click', (e) => {
      const pill = e.target.closest('.filter-pill');
      if (!pill) return;
      state.resultFilter = pill.dataset.filter;
      $('resultFilters').querySelectorAll('.filter-pill').forEach((p) => {
        p.classList.toggle('active', p === pill);
      });
      renderJournal();
    });

    // Modal controls
    $('pairChips').addEventListener('click', (e) => {
      const chip = e.target.closest('.pair-chip');
      if (!chip) return;
      $('pairInput').value = chip.dataset.pair;
      updateAutoCalc();
    });
    $('directionGroup').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (btn) {
        setDirectionUI(btn.dataset.val);
        updateAutoCalc();
      }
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

    ['pairInput', 'entryInput', 'exitInput', 'slInput', 'tpInput'].forEach((id) => {
      $(id).addEventListener('input', updateAutoCalc);
    });

    // Screenshot upload
    $('addScreenshotBtn').addEventListener('click', () => $('screenshotInput').click());
    $('removeScreenshotBtn').addEventListener('click', () => {
      $('screenshotInput').value = '';
      updateScreenshotUI(null);
    });
    $('screenshotInput').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const dataUrl = await compressImage(file);
        updateScreenshotUI(dataUrl);
      } catch (_err) {
        showToast('Could not read image');
      }
    });

    // Save trade
    $('tradeForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const pair = $('pairInput').value.trim().toUpperCase();
      if (!pair) {
        $('pairInput').focus();
        return;
      }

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

      const manualPips = $('pipsInput').value.trim();
      const trade = {
        id: state.editingId || uid(),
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
        notes: $('notesInput').value.trim(),
        screenshot: state.formScreenshot,
        updatedAt: new Date().toISOString()
      };

      await FXDB.saveTrade(trade);
      state.trades = await FXDB.getAllTrades();
      closeTradeDialog();
      renderAll();
      showToast(t('toastSaved'));

      if (state.settings.autoSync && state.settings.syncUrl && navigator.onLine) {
        syncPush(true);
      }
    });

    // Delete trade
    $('deleteTradeBtn').addEventListener('click', async () => {
      if (!state.editingId) return;
      if (!confirm(t('confirmDelete'))) return;
      await FXDB.deleteTrade(state.editingId);
      state.trades = await FXDB.getAllTrades();
      closeTradeDialog();
      renderAll();
      showToast(t('toastDeleted'));
      if (state.settings.autoSync && state.settings.syncUrl && navigator.onLine) {
        syncPush(true);
      }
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
      await FXDB.saveSettings(state.settings);
      showToast(t('toastSettingsSaved'));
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
      showToast(t('toastSettingsSaved'));
    });

    // Load sample / Clear all
    $('loadSampleBtn').addEventListener('click', async () => {
      const samples = getSampleTrades();
      await FXDB.saveTradesBulk(samples);
      state.trades = await FXDB.getAllTrades();
      renderAll();
      showToast(t('toastSaved'));
    });
    $('clearAllBtn').addEventListener('click', async () => {
      if (!confirm(t('confirmClearAll'))) return;
      await FXDB.clearAllData();
      state.settings = Object.assign({}, FXDB.DEFAULT_SETTINGS);
      state.trades = [];
      renderAll();
      showToast(t('toastDeleted'));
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

    // Close dialog on backdrop click
    $('tradeDialog').addEventListener('click', (e) => {
      if (e.target === $('tradeDialog')) closeTradeDialog();
    });
  }

  async function init() {
    state.settings = await FXDB.getSettings();
    state.trades = await FXDB.getAllTrades();

    // Register Service Worker for 100% offline launch
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }

    bindEvents();
    renderAll();
  }

  init();
})();
