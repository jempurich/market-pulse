/**
 * Daily GitHub Sync & Automated Take Profit / Cut Loss Email Alerts
 */

function syncMarketDataFromGithub() {
  ensureSheetSetup_();
  var settings = getSettings_();
  var repo = settings.github_repo || 'jempurich/market-pulse';
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');

  var url, headers;
  if (token) {
    url = 'https://api.github.com/repos/' + repo + '/contents/data/latest.json';
    headers = {
      'Accept': 'application/vnd.github.v3.raw',
      'Authorization': 'Bearer ' + token,
      'User-Agent': 'MarketPulse-GAS'
    };
  } else {
    // Use raw.githubusercontent.com CDN for public repos (no API rate limit on GAS shared IPs)
    url = 'https://raw.githubusercontent.com/' + repo + '/main/data/latest.json?t=' + Date.now();
    headers = { 'User-Agent': 'MarketPulse-GAS' };
  }

  var resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    headers: headers
  });

  if (resp.getResponseCode() !== 200) {
    throw new Error('GitHub sync failed (' + resp.getResponseCode() + '): ' + resp.getContentText().slice(0, 200));
  }

  var text = resp.getContentText();
  var parsed = JSON.parse(text);
  saveMarketCache_(parsed);
  return parsed;
}

function checkOpenPositionAlerts() {
  ensureSheetSetup_();
  var settings = getSettings_();
  var email = settings.alert_email || Session.getEffectiveUser().getEmail();
  var trades = readTrades_();
  var openTrades = trades.filter(function(t) { return String(t.status).toUpperCase() === 'OPEN'; });
  if (openTrades.length === 0) return 'No open positions';

  var tickers = openTrades.map(function(t) { return t.ticker; });
  var quotes = fetchYahooQuotes_(tickers, true);
  var ss = getSpreadsheet_();
  var shLog = ss.getSheetByName(SHEET_TABS.TRADE_LOG);
  var shAlert = ss.getSheetByName(SHEET_TABS.ALERT_LOG);
  var appUrl = settings.webapp_url || ss.getUrl();
  var sentCount = 0;

  openTrades.forEach(function(t) {
    var q = quotes[t.ticker];
    if (!q || !q.price) return;
    var px = q.price;

    // 1. Cut Loss Check
    if (t.stop_loss > 0 && px <= t.stop_loss && t.alert_sl_sent !== 'YES') {
      sendPriceAlertEmail_(email, t, px, 'CUT_LOSS', t.stop_loss, appUrl);
      shLog.getRange(t._row, 19).setValue('YES');
      shAlert.appendRow([
        Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
        t.trade_id, t.ticker, 'CUT_LOSS', px, t.stop_loss, email
      ]);
      sentCount++;
    }

    // 2. Take Profit (+2R) Check
    if (t.target_2r > 0 && px >= t.target_2r && t.alert_tp_sent !== 'YES') {
      sendPriceAlertEmail_(email, t, px, 'TAKE_PROFIT', t.target_2r, appUrl);
      shLog.getRange(t._row, 18).setValue('YES');
      shAlert.appendRow([
        Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
        t.trade_id, t.ticker, 'TAKE_PROFIT', px, t.target_2r, email
      ]);
      sentCount++;
    }
  });

  return 'Checked ' + openTrades.length + ' open positions, sent ' + sentCount + ' alerts.';
}

function sendPriceAlertEmail_(toEmail, trade, livePrice, alertType, triggerPrice, appUrl) {
  var isTP = alertType === 'TAKE_PROFIT';
  var pnlUsd = (livePrice - trade.entry_price) * trade.shares;
  var pnlPct = trade.entry_price > 0 ? ((livePrice - trade.entry_price) / trade.entry_price) * 100 : 0;
  var accent = isTP ? '#10b981' : '#f43f5e';
  var title = isTP
    ? '💰 ถึงเป้า Take Profit (+2R): ' + trade.ticker + ' @ $' + livePrice.toFixed(2)
    : '✂️ แจ้งเตือน Cut Loss: ' + trade.ticker + ' @ $' + livePrice.toFixed(2);
  var actionHint = isTP
    ? 'ราคาชนเป้าหมาย +2R แล้ว แนะนำแบ่งขายทำกำไรครึ่งหนึ่งและขยับ Stop-loss ขึ้นมาที่ราคาทุน ($' + trade.entry_price.toFixed(2) + ')'
    : 'ราคาหลุดจุด Stop-loss ($' + triggerPrice.toFixed(2) + ') แล้ว แนะนำตัดขาดทุนตามแผนและบันทึกปิดไม้';

  var html = [
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;background:#0f172a;color:#f1f5f9;padding:24px;border-radius:14px;border:1px solid #1e293b;">',
    '  <div style="font-size:12px;color:#94a3b8;text-transform:uppercase;letter-spacing:1px;">US Market Pulse Alert</div>',
    '  <h2 style="margin:8px 0 12px;color:' + accent + ';">' + title + '</h2>',
    '  <p style="font-size:14px;color:#cbd5e1;line-height:1.6;">' + actionHint + '</p>',
    '  <table style="width:100%;border-collapse:collapse;margin:16px 0;background:#1e293b;border-radius:10px;overflow:hidden;">',
    '    <tr><td style="padding:10px 14px;color:#94a3b8;font-size:13px;">ราคาปัจจุบัน</td><td style="padding:10px 14px;font-weight:bold;text-align:right;font-size:15px;">$' + livePrice.toFixed(2) + '</td></tr>',
    '    <tr><td style="padding:10px 14px;color:#94a3b8;font-size:13px;">ราคาทุน / จำนวน</td><td style="padding:10px 14px;text-align:right;">$' + trade.entry_price.toFixed(2) + ' (' + trade.shares + ' หุ้น)</td></tr>',
    '    <tr><td style="padding:10px 14px;color:#94a3b8;font-size:13px;">จุดแจ้งเตือน</td><td style="padding:10px 14px;text-align:right;">$' + triggerPrice.toFixed(2) + '</td></tr>',
    '    <tr><td style="padding:10px 14px;color:#94a3b8;font-size:13px;">กำไร / ขาดทุนโดยประมาณ</td><td style="padding:10px 14px;font-weight:bold;text-align:right;color:' + accent + ';">' + (pnlUsd >= 0 ? '+' : '') + '$' + pnlUsd.toFixed(2) + ' (' + (pnlPct >= 0 ? '+' : '') + pnlPct.toFixed(2) + '%)</td></tr>',
    '  </table>',
    '  <div style="text-align:center;margin-top:20px;">',
    '    <a href="' + appUrl + '" style="display:inline-block;background:' + accent + ';color:#061018;font-weight:bold;text-decoration:none;padding:12px 22px;border-radius:10px;font-size:14px;">เปิด Dashboard เพื่อกดบันทึกว่า "ขายแล้ว"</a>',
    '  </div>',
    '</div>'
  ].join('');

  MailApp.sendEmail({
    to: toEmail,
    subject: '[Market Pulse] ' + title,
    htmlBody: html
  });
}

function sendTestAlertEmail() {
  ensureSheetSetup_();
  var settings = getSettings_();
  var email = settings.alert_email || Session.getEffectiveUser().getEmail();
  var appUrl = settings.webapp_url || getSpreadsheet_().getUrl();
  sendPriceAlertEmail_(
    email,
    { ticker: 'REGN', entry_price: 1022.69, shares: 5, stop_loss: 978.97, target_2r: 1110.13 },
    1112.50,
    'TAKE_PROFIT',
    1110.13,
    appUrl
  );
  return 'ส่งอีเมลทดสอบไปที่ ' + email + ' เรียบร้อยแล้ว';
}

function setupTriggers() {
  var existing = ScriptApp.getProjectTriggers();
  existing.forEach(function(tr) {
    var fn = tr.getHandlerFunction();
    if (fn === 'syncMarketDataFromGithub' || fn === 'checkOpenPositionAlerts') {
      ScriptApp.deleteTrigger(tr);
    }
  });

  // Daily market sync at 06:30 BKK (after GitHub Actions runs at 06:00 BKK)
  ScriptApp.newTrigger('syncMarketDataFromGithub')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .nearMinute(30)
    .create();

  // Check open position prices every 15 minutes for TP / Cut Loss alerts
  ScriptApp.newTrigger('checkOpenPositionAlerts')
    .timeBased()
    .everyMinutes(15)
    .create();

  return 'Installed triggers: syncMarketDataFromGithub (06:30 daily) + checkOpenPositionAlerts (every 15 min)';
}
