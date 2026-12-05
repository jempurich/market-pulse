/**
 * Market Pulse — Personal US Trading & Portfolio Manager (GAS Web App)
 * Sheet-backed backend with live Yahoo Finance quotes, portfolio exposure & heat guardrails,
 * one-click Buy/Sell logging, and email alerts (Alerts.js).
 */

var SHEET_TABS = {
  SETTINGS: 'Settings',
  TRADE_LOG: 'Trade_Log',
  MARKET_CACHE: 'Market_Cache',
  ALERT_LOG: 'Alert_Log'
};

var TRADE_HEADERS = [
  'trade_id', 'status', 'ticker', 'sector', 'entry_date', 'entry_price', 'shares',
  'stop_loss', 'target_2r', 'target_3r', 'exit_date', 'exit_price', 'exit_reason',
  'pnl_usd', 'pnl_pct', 'r_multiple', 'notes', 'alert_tp_sent', 'alert_sl_sent'
];

var DEFAULT_SETTINGS = {
  portfolio_equity: 50000,
  risk_per_trade_pct: 0.5,
  max_position_pct: 15,
  max_sector_pct: 40,
  max_portfolio_heat_pct: 4.0,
  alert_email: 'jempurich@gmail.com',
  github_repo: 'jempurich/market-pulse',
  webapp_url: 'https://script.google.com/macros/s/AKfycbwEKgznIMTpkJOOwJbhBlr5r3_JgJ0QsmJT2re0MhO0enln0DaZKx9FbKL6Zzd-U_ry/exec'
};

function doGet() {
  ensureSheetSetup_();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('US Market Pulse | Trading & Portfolio Manager')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var props = PropertiesService.getScriptProperties();
  var sid = props.getProperty('SPREADSHEET_ID');
  if (sid) return SpreadsheetApp.openById(sid);
  throw new Error('SPREADSHEET_ID not configured in Script Properties.');
}

function ensureSheetSetup_() {
  var ss = getSpreadsheet_();

  // 1. Settings tab
  var shSet = ss.getSheetByName(SHEET_TABS.SETTINGS);
  if (!shSet) {
    shSet = ss.insertSheet(SHEET_TABS.SETTINGS);
    shSet.getRange(1, 1, 1, 2).setValues([['key', 'value']]).setFontWeight('bold');
    var rows = Object.keys(DEFAULT_SETTINGS).map(function(k) { return [k, DEFAULT_SETTINGS[k]]; });
    shSet.getRange(2, 1, rows.length, 2).setValues(rows);
    shSet.setFrozenRows(1);
    shSet.autoResizeColumns(1, 2);
  }

  // 2. Trade_Log tab
  var shLog = ss.getSheetByName(SHEET_TABS.TRADE_LOG);
  if (!shLog) {
    shLog = ss.insertSheet(SHEET_TABS.TRADE_LOG);
    shLog.getRange(1, 1, 1, TRADE_HEADERS.length).setValues([TRADE_HEADERS]).setFontWeight('bold');
    shLog.setFrozenRows(1);
  }

  // 3. Market_Cache tab
  var shMkt = ss.getSheetByName(SHEET_TABS.MARKET_CACHE);
  if (!shMkt) {
    shMkt = ss.insertSheet(SHEET_TABS.MARKET_CACHE);
    shMkt.getRange(1, 1, 1, 2).setValues([['updated_at', 'payload_json']]).setFontWeight('bold');
    shMkt.setFrozenRows(1);
  }

  // 4. Alert_Log tab
  var shAlert = ss.getSheetByName(SHEET_TABS.ALERT_LOG);
  if (!shAlert) {
    shAlert = ss.insertSheet(SHEET_TABS.ALERT_LOG);
    shAlert.getRange(1, 1, 1, 7)
      .setValues([['timestamp', 'trade_id', 'ticker', 'alert_type', 'live_price', 'trigger_price', 'email_to']])
      .setFontWeight('bold');
    shAlert.setFrozenRows(1);
  }

  // Remove default empty Sheet1 if present and we have our tabs
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) {
    ss.deleteSheet(def);
  }
}

function getSettings_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.SETTINGS);
  var out = JSON.parse(JSON.stringify(DEFAULT_SETTINGS));
  if (!sh || sh.getLastRow() < 2) return out;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  vals.forEach(function(r) {
    var k = String(r[0] || '').trim();
    if (!k) return;
    var v = r[1];
    if (typeof DEFAULT_SETTINGS[k] === 'number') {
      var n = parseFloat(v);
      if (!isNaN(n)) out[k] = n;
    } else {
      out[k] = String(v || '').trim();
    }
  });
  return out;
}

function updateSettings(payload) {
  ensureSheetSetup_();
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.SETTINGS);
  var current = getSettings_();
  Object.keys(DEFAULT_SETTINGS).forEach(function(k) {
    if (payload && payload[k] !== undefined && payload[k] !== null && payload[k] !== '') {
      if (typeof DEFAULT_SETTINGS[k] === 'number') {
        var n = parseFloat(payload[k]);
        if (!isNaN(n)) current[k] = n;
      } else {
        current[k] = String(payload[k]).trim();
      }
    }
  });
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([['key', 'value']]).setFontWeight('bold');
  var rows = Object.keys(current).map(function(k) { return [k, current[k]]; });
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  return getDashboardData();
}

function readTrades_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.TRADE_LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, TRADE_HEADERS.length).getValues();
  var list = [];
  vals.forEach(function(r, idx) {
    if (!r[0]) return;
    var obj = { _row: idx + 2 };
    TRADE_HEADERS.forEach(function(h, c) {
      var v = r[c];
      if (v instanceof Date) {
        obj[h] = Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd');
      } else {
        obj[h] = v;
      }
    });
    obj.entry_price = parseFloat(obj.entry_price) || 0;
    obj.shares = parseFloat(obj.shares) || 0;
    obj.stop_loss = parseFloat(obj.stop_loss) || 0;
    obj.target_2r = parseFloat(obj.target_2r) || 0;
    obj.target_3r = parseFloat(obj.target_3r) || 0;
    obj.exit_price = obj.exit_price !== '' ? parseFloat(obj.exit_price) : null;
    obj.pnl_usd = obj.pnl_usd !== '' ? parseFloat(obj.pnl_usd) : null;
    obj.pnl_pct = obj.pnl_pct !== '' ? parseFloat(obj.pnl_pct) : null;
    obj.r_multiple = obj.r_multiple !== '' ? parseFloat(obj.r_multiple) : null;
    list.push(obj);
  });
  return list;
}

function getMarketData_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.MARKET_CACHE);
  if (sh && sh.getLastRow() >= 2) {
    var raw = sh.getRange(2, 2).getValue();
    if (raw) {
      try {
        return JSON.parse(raw);
      } catch (e) {
        // fall through to sync
      }
    }
  }
  try {
    return syncMarketDataFromGithub();
  } catch (e) {
    return null;
  }
}

function saveMarketCache_(payloadObj) {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.MARKET_CACHE);
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var jsonStr = typeof payloadObj === 'string' ? payloadObj : JSON.stringify(payloadObj);
  sh.getRange(2, 1, 1, 2).setValues([[nowStr, jsonStr]]);
}

function fetchYahooQuotes_(tickers, bypassCache) {
  var out = {};
  if (!tickers || tickers.length === 0) return out;
  var cache = CacheService.getScriptCache();
  var unique = [];
  tickers.forEach(function(t) {
    var s = String(t || '').trim().toUpperCase();
    if (s && unique.indexOf(s) === -1) unique.push(s);
  });

  unique.forEach(function(sym) {
    var cacheKey = 'yf_' + sym;
    if (!bypassCache) {
      var cached = cache.get(cacheKey);
      if (cached) {
        try {
          out[sym] = JSON.parse(cached);
          return;
        } catch (e) {}
      }
    }
    try {
      var url = 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(sym) + '?interval=1d&range=5d';
      var resp = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        headers: { 'User-Agent': 'Mozilla/5.0' }
      });
      if (resp.getResponseCode() === 200) {
        var data = JSON.parse(resp.getContentText());
        var meta = data && data.chart && data.chart.result && data.chart.result[0] && data.chart.result[0].meta;
        if (meta && meta.regularMarketPrice) {
          var px = parseFloat(meta.regularMarketPrice);
          var prev = parseFloat(meta.chartPreviousClose || meta.previousClose || px);
          var chgPct = prev > 0 ? ((px - prev) / prev) * 100 : 0;
          var q = {
            price: Math.round(px * 100) / 100,
            prev_close: Math.round(prev * 100) / 100,
            change_pct: Math.round(chgPct * 100) / 100
          };
          out[sym] = q;
          cache.put(cacheKey, JSON.stringify(q), 120);
        }
      }
    } catch (e) {
      // ignore single ticker error
    }
  });
  return out;
}

function buildPortfolioAnalysis_(trades, quotes, settings, market) {
  var equity = settings.portfolio_equity || 50000;
  var targetMin = (market && market.regime && market.regime.target_min_pct !== undefined) ? market.regime.target_min_pct : 50;
  var targetMax = (market && market.regime && market.regime.target_max_pct !== undefined) ? market.regime.target_max_pct : 75;

  var openTrades = [];
  var closedTrades = [];
  var investedCost = 0;
  var marketValue = 0;
  var openRiskUsd = 0;
  var sectorTotals = {};
  var warnings = [];

  trades.forEach(function(t) {
    if (String(t.status).toUpperCase() === 'OPEN') {
      var q = quotes[t.ticker];
      var livePx = q ? q.price : t.entry_price;
      var cost = t.entry_price * t.shares;
      var val = livePx * t.shares;
      var uPnl = val - cost;
      var uPnlPct = cost > 0 ? (uPnl / cost) * 100 : 0;
      var riskPerShare = Math.max(0, t.entry_price - t.stop_loss);
      var currentRisk = Math.max(0, (livePx - t.stop_loss) * t.shares);
      var posPct = equity > 0 ? (val / equity) * 100 : 0;
      var rNow = riskPerShare > 0 ? (livePx - t.entry_price) / riskPerShare : 0;

      // Signal badge for live price vs TP / SL
      var signal = 'HOLD';
      if (t.stop_loss > 0 && livePx <= t.stop_loss) signal = 'HIT_SL';
      else if (t.target_2r > 0 && livePx >= t.target_2r) signal = 'HIT_TP';
      else if (t.stop_loss > 0 && livePx <= t.stop_loss * 1.02) signal = 'NEAR_SL';
      else if (t.target_2r > 0 && livePx >= t.target_2r * 0.98) signal = 'NEAR_TP';

      investedCost += cost;
      marketValue += val;
      openRiskUsd += currentRisk;

      var sec = t.sector || 'Other';
      sectorTotals[sec] = (sectorTotals[sec] || 0) + val;

      if (posPct > settings.max_position_pct) {
        warnings.push(t.ticker + ' มีสัดส่วน ' + posPct.toFixed(1) + '% เกินเพดานรายตัว (' + settings.max_position_pct + '%)');
      }

      openTrades.push({
        trade_id: t.trade_id,
        ticker: t.ticker,
        sector: sec,
        entry_date: t.entry_date,
        entry_price: t.entry_price,
        shares: t.shares,
        stop_loss: t.stop_loss,
        target_2r: t.target_2r,
        target_3r: t.target_3r,
        live_price: livePx,
        day_change_pct: q ? q.change_pct : 0,
        cost_usd: Math.round(cost * 100) / 100,
        value_usd: Math.round(val * 100) / 100,
        pos_pct: Math.round(posPct * 10) / 10,
        unrealized_pnl: Math.round(uPnl * 100) / 100,
        unrealized_pct: Math.round(uPnlPct * 100) / 100,
        r_now: Math.round(rNow * 100) / 100,
        risk_usd: Math.round(currentRisk * 100) / 100,
        signal: signal,
        notes: t.notes || '',
        alert_tp_sent: t.alert_tp_sent === 'YES',
        alert_sl_sent: t.alert_sl_sent === 'YES'
      });
    } else {
      closedTrades.push(t);
    }
  });

  Object.keys(sectorTotals).forEach(function(sec) {
    var secPct = equity > 0 ? (sectorTotals[sec] / equity) * 100 : 0;
    if (secPct > settings.max_sector_pct) {
      warnings.push('กลุ่ม ' + sec + ' กระจุกตัว ' + secPct.toFixed(1) + '% เกินเพดานกลุ่ม (' + settings.max_sector_pct + '%)');
    }
  });

  var exposurePct = equity > 0 ? (marketValue / equity) * 100 : 0;
  var heatPct = equity > 0 ? (openRiskUsd / equity) * 100 : 0;
  var cashUsd = Math.max(0, equity - marketValue);
  var unrealizedPnl = marketValue - investedCost;
  var unrealizedPct = investedCost > 0 ? (unrealizedPnl / investedCost) * 100 : 0;

  // Exposure verdict (holding too much or too little?)
  var exposureStatus = 'ON_TARGET';
  var exposureLabel = 'สัดส่วนเหมาะสม (On-Target)';
  var exposureAdvice = 'สัดส่วนการถือหุ้นอยู่ในกรอบที่เหมาะกับภาวะตลาดวันนี้ (' + targetMin + '% ถึง ' + targetMax + '%)';
  var deltaUsd = 0;

  if (exposurePct > targetMax) {
    exposureStatus = 'OVER_EXPOSED';
    deltaUsd = Math.round(marketValue - (equity * targetMax / 100));
    exposureLabel = 'ถือหุ้นเยอะเกินไป (Over-Exposed)';
    exposureAdvice = 'ถือเกินเพดานตลาดวันนี้ไป ' + (exposurePct - targetMax).toFixed(1) + '% (ประมาณ $' + deltaUsd.toLocaleString() + ') แนะนำงดเปิดไม้ใหม่หรือทยอยแบ่งขายทำกำไร';
    warnings.unshift('พอร์ตถือหุ้นเกินเพดานภาวะตลาด (' + exposurePct.toFixed(1) + '% > ' + targetMax + '%)');
  } else if (exposurePct < targetMin) {
    exposureStatus = 'UNDER_EXPOSED';
    deltaUsd = Math.round((equity * targetMin / 100) - marketValue);
    exposureLabel = 'ถือหุ้นน้อยไป / เงินสดเยอะ (Under-Exposed)';
    exposureAdvice = 'ยังมีพื้นที่เพิ่มน้ำหนักเข้ากลุ่มนำตลาดได้อีกอย่างน้อย ~$' + deltaUsd.toLocaleString() + ' เพื่อให้ถึงกรอบล่าง ' + targetMin + '%';
  }

  if (heatPct > settings.max_portfolio_heat_pct) {
    warnings.unshift('Portfolio Heat (ความเสี่ยงรวมถ้าโดน Stop ทุกตัว) อยู่ที่ ' + heatPct.toFixed(2) + '% เกินเกณฑ์ ' + settings.max_portfolio_heat_pct + '%');
  }

  // Closed stats
  var winCount = 0;
  var realizedPnl = 0;
  var rSum = 0;
  var rCount = 0;
  closedTrades.forEach(function(c) {
    if (c.pnl_usd !== null) {
      realizedPnl += c.pnl_usd;
      if (c.pnl_usd > 0) winCount++;
    }
    if (c.r_multiple !== null) {
      rSum += c.r_multiple;
      rCount++;
    }
  });
  var winRate = closedTrades.length > 0 ? (winCount / closedTrades.length) * 100 : 0;
  var avgR = rCount > 0 ? rSum / rCount : 0;

  return {
    total_equity: equity,
    invested_cost: Math.round(investedCost * 100) / 100,
    market_value: Math.round(marketValue * 100) / 100,
    cash_usd: Math.round(cashUsd * 100) / 100,
    exposure_pct: Math.round(exposurePct * 10) / 10,
    target_min_pct: targetMin,
    target_max_pct: targetMax,
    exposure_status: exposureStatus,
    exposure_label: exposureLabel,
    exposure_advice: exposureAdvice,
    delta_usd: deltaUsd,
    portfolio_heat_usd: Math.round(openRiskUsd * 100) / 100,
    portfolio_heat_pct: Math.round(heatPct * 100) / 100,
    max_heat_pct: settings.max_portfolio_heat_pct,
    unrealized_pnl: Math.round(unrealizedPnl * 100) / 100,
    unrealized_pct: Math.round(unrealizedPct * 100) / 100,
    realized_pnl: Math.round(realizedPnl * 100) / 100,
    closed_count: closedTrades.length,
    win_count: winCount,
    win_rate_pct: Math.round(winRate * 10) / 10,
    avg_r: Math.round(avgR * 100) / 100,
    warnings: warnings,
    open_trades: openTrades,
    closed_trades: closedTrades.reverse()
  };
}

function getDashboardData() {
  ensureSheetSetup_();
  var settings = getSettings_();
  var market = getMarketData_();
  var trades = readTrades_();

  var openTickers = trades
    .filter(function(t) { return String(t.status).toUpperCase() === 'OPEN'; })
    .map(function(t) { return t.ticker; });
  var quotes = fetchYahooQuotes_(openTickers, false);

  var portfolio = buildPortfolioAnalysis_(trades, quotes, settings, market);
  var ss = getSpreadsheet_();

  return JSON.parse(JSON.stringify({
    market: market,
    portfolio: portfolio,
    settings: settings,
    sheet_url: ss.getUrl(),
    server_time: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss')
  }));
}

function recordBuy(payload) {
  ensureSheetSetup_();
  var ticker = String(payload.ticker || '').trim().toUpperCase();
  var entry = parseFloat(payload.entry_price);
  var shares = parseFloat(payload.shares);
  var stop = parseFloat(payload.stop_loss);
  if (!ticker || isNaN(entry) || entry <= 0 || isNaN(shares) || shares <= 0 || isNaN(stop) || stop <= 0) {
    throw new Error('กรุณากรอกข้อมูลชื่อหุ้น ราคาเข้า จำนวนหุ้น และ Stop-loss ให้ครบถ้วน');
  }

  var risk = Math.max(0.01, entry - stop);
  var t2r = payload.target_2r ? parseFloat(payload.target_2r) : Math.round((entry + risk * 2) * 100) / 100;
  var t3r = payload.target_3r ? parseFloat(payload.target_3r) : Math.round((entry + risk * 3) * 100) / 100;
  var now = new Date();
  var tradeId = 'TR-' + Utilities.formatDate(now, 'Asia/Bangkok', 'yyyyMMdd-HHmmss');
  var entryDate = payload.entry_date || Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy-MM-dd');

  var row = [
    tradeId,
    'OPEN',
    ticker,
    String(payload.sector || 'Other').trim(),
    entryDate,
    entry,
    shares,
    stop,
    t2r,
    t3r,
    '',
    '',
    '',
    '',
    '',
    '',
    String(payload.notes || '').trim(),
    'NO',
    'NO'
  ];

  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.TRADE_LOG);
  sh.appendRow(row);
  return getDashboardData();
}

function recordSell(payload) {
  ensureSheetSetup_();
  var tradeId = String(payload.trade_id || '').trim();
  var exitPrice = parseFloat(payload.exit_price);
  var reason = String(payload.exit_reason || 'Manual Exit').trim();
  if (!tradeId || isNaN(exitPrice) || exitPrice <= 0) {
    throw new Error('กรุณาระบุราคาขายให้ถูกต้อง');
  }

  var trades = readTrades_();
  var target = null;
  for (var i = 0; i < trades.length; i++) {
    if (trades[i].trade_id === tradeId) {
      target = trades[i];
      break;
    }
  }
  if (!target) throw new Error('ไม่พบรายการ ' + tradeId);

  var pnlUsd = (exitPrice - target.entry_price) * target.shares;
  var cost = target.entry_price * target.shares;
  var pnlPct = cost > 0 ? (pnlUsd / cost) * 100 : 0;
  var riskPerShare = target.entry_price - target.stop_loss;
  var rMult = riskPerShare > 0 ? (exitPrice - target.entry_price) / riskPerShare : 0;
  var exitDate = payload.exit_date || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');

  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_TABS.TRADE_LOG);
  var r = target._row;
  sh.getRange(r, 2).setValue('CLOSED');
  sh.getRange(r, 11, 1, 6).setValues([[
    exitDate,
    exitPrice,
    reason,
    Math.round(pnlUsd * 100) / 100,
    Math.round(pnlPct * 100) / 100,
    Math.round(rMult * 100) / 100
  ]]);
  if (payload.notes) {
    var mergedNotes = (target.notes ? target.notes + ' | ' : '') + String(payload.notes).trim();
    sh.getRange(r, 17).setValue(mergedNotes);
  }
  return getDashboardData();
}

function deleteTrade(tradeId) {
  ensureSheetSetup_();
  var trades = readTrades_();
  for (var i = 0; i < trades.length; i++) {
    if (trades[i].trade_id === tradeId) {
      var sh = getSpreadsheet_().getSheetByName(SHEET_TABS.TRADE_LOG);
      sh.deleteRow(trades[i]._row);
      return getDashboardData();
    }
  }
  throw new Error('ไม่พบรายการ ' + tradeId);
}

function refreshMarketNow() {
  ensureSheetSetup_();
  syncMarketDataFromGithub();
  return getDashboardData();
}
