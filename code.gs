/**
 * Personal Telegram Count Tracker
 * Google Apps Script + Telegram Bot API + Google Sheets
 * India timezone: Asia/Kolkata
 *
 * Required Script Properties:
 *   BOT_TOKEN
 *   SPREADSHEET_ID
 *   OWNER_USER_ID
 *   OWNER_CHAT_ID
 *
 * WEBHOOK_SECRET is not used in this polling version. It may remain in
 * Script Properties, but it is safe to remove.
 *
 * Setup order:
 *   1. Run testConfiguration()
 *   2. Run setupSheets()
 *   3. Run startPolling() once and approve permissions
 */

const APP = Object.freeze({
  TIME_ZONE: 'Asia/Kolkata',
  TRANSACTIONS_SHEET: 'Transactions',
  DAILY_SHEET: 'Daily_Summary',
  DASHBOARD_SHEET: 'Dashboard',
  MAX_GRAPH_DAYS: 366,
  TRANSACTION_HEADERS: [
    'Timestamp',
    'Date',
    'Count',
    'Telegram Update ID',
    'Telegram Message ID',
    'Original Message'
  ],
  DAILY_HEADERS: ['Date', 'Total Count'],
  MAX_COUNT_ABS: 1000000000000
});

/** Run once to verify the four required Script Properties and sheet access. */
function testConfiguration() {
  const cfg = getConfig_();
  const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
  Logger.log(JSON.stringify({
    configurationValid: true,
    spreadsheetName: ss.getName(),
    ownerUserIdConfigured: Boolean(cfg.ownerUserId),
    ownerChatIdConfigured: Boolean(cfg.ownerChatId)
  }));
}

/** Run once. Creates the two required tabs and formats their columns. */
function setupSheets() {
  const cfg = getConfig_();
  const ss = SpreadsheetApp.openById(cfg.spreadsheetId);
  ss.setSpreadsheetTimeZone(APP.TIME_ZONE);

  const tx = getOrCreateSheet_(ss, APP.TRANSACTIONS_SHEET);
  ensureHeaders_(tx, APP.TRANSACTION_HEADERS);
  tx.setFrozenRows(1);
  tx.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  tx.getRange('B:B').setNumberFormat('dd/MM/yyyy');
  tx.getRange('C:C').setNumberFormat('#,##0;[Red]-#,##0');
  tx.autoResizeColumns(1, APP.TRANSACTION_HEADERS.length);

  const daily = getOrCreateSheet_(ss, APP.DAILY_SHEET);
  ensureHeaders_(daily, APP.DAILY_HEADERS);
  daily.setFrozenRows(1);
  daily.getRange('A:A').setNumberFormat('dd/MM/yyyy');
  daily.getRange('B:B').setNumberFormat('#,##0;[Red]-#,##0');
  daily.autoResizeColumns(1, APP.DAILY_HEADERS.length);

  getOrCreateSheet_(ss, APP.DASHBOARD_SHEET);
  refreshDashboard_();
  Logger.log('Sheets are ready: ' + ss.getName() + ' (including Dashboard).');
}

/**
 * Run once after setupSheets(). This removes any webhook, clears old pending
 * Telegram updates, installs one one-minute trigger, and starts polling.
 */
function startPolling() {
  const cfg = getConfig_();

  // getUpdates cannot be used while a webhook is active.
  telegramApi_('deleteWebhook', { drop_pending_updates: true });

  // Avoid creating multiple one-minute triggers if this function is run again.
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'pollUpdates') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('pollUpdates')
    .timeBased()
    .everyMinutes(1)
    .create();

  // Set a baseline only if this is the first run. Do not reset an existing cursor.
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('LAST_PROCESSED_UPDATE_ID')) {
    props.setProperty('LAST_PROCESSED_UPDATE_ID', '0');
  }

  pollUpdates();
  sendTelegramMessage_(cfg.ownerChatId,
    'Your Personal Count Tracker is running. Send a number such as 108.\nUse /help for commands.');
  Logger.log('Polling started. A trigger will check Telegram approximately once per minute.');
}

/** Stops the automatic one-minute polling trigger. */
function stopPolling() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'pollUpdates') {
      ScriptApp.deleteTrigger(trigger);
      removed++;
    }
  });
  Logger.log('Removed polling triggers: ' + removed);
}

/** Optional diagnostic: checks that Telegram recognizes the bot. */
function checkBotConnection() {
  const result = telegramApi_('getMe', {});
  const bot = result.result || {};
  Logger.log(JSON.stringify({
    connected: Boolean(result.ok),
    botName: bot.first_name || '',
    botUsername: bot.username || ''
  }));
}

/** Runs automatically every minute. You can also run it manually for testing. */
function pollUpdates() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('Another poll is already running; this execution will exit.');
    return;
  }

  try {
    const props = PropertiesService.getScriptProperties();
    const lastIdText = props.getProperty('LAST_PROCESSED_UPDATE_ID');
    const request = {
      timeout: 0,
      limit: 100,
      allowed_updates: ['message']
    };
    if (lastIdText !== null && lastIdText !== '') {
      request.offset = Number(lastIdText) + 1;
    }

    const response = telegramApi_('getUpdates', request);
    const updates = response.result || [];

    updates.forEach(update => {
      try {
        processUpdate_(update);
        // Advance the cursor only after this update has been handled.
        props.setProperty('LAST_PROCESSED_UPDATE_ID', String(update.update_id));
      } catch (err) {
        Logger.log('Could not process Telegram update ' + update.update_id + ': ' +
          (err.stack || err.message || err));
        // Stop this batch. The next poll will request this update again.
        throw err;
      }
    });

    if (updates.length) {
      Logger.log('Processed Telegram updates: ' + updates.length);
    }
  } finally {
    lock.releaseLock();
  }
}

function processUpdate_(update) {
  if (!update || typeof update.update_id !== 'number') return;

  const updateId = String(update.update_id);
  const message = update.message;
  if (!message || !message.from || !message.chat) return;

  const cfg = getConfig_();
  // Only allow your configured Telegram account in its private one-to-one chat.
  if (String(message.from.id) !== cfg.ownerUserId ||
      String(message.chat.id) !== cfg.ownerChatId ||
      message.chat.type !== 'private') {
    return;
  }

  const messageText = String(message.text || '').trim();
  if (!messageText) return;

  // Protect number entries from being added twice if an execution is retried.
  if (transactionHasUpdateId_(updateId)) return;

  processOwnerMessage_(message, updateId, messageText);
}

function processOwnerMessage_(message, updateId, messageText) {
  const commandToken = messageText.split(/\s+/)[0].split('@')[0].toLowerCase();
  const dateKey = dateKeyFromUnix_(message.date);

  if (messageText.charAt(0) === '/') {
    handleCommand_(message, updateId, messageText, commandToken, dateKey);
    return;
  }

  if (!/^[+-]?\d+$/.test(messageText)) {
    sendTelegramMessage_(message.chat.id,
      'I could not understand that entry. Send a whole number such as 108 or -108, or use /help.');
    return;
  }

  const count = Number(messageText);
  if (!Number.isSafeInteger(count) || Math.abs(count) > APP.MAX_COUNT_ABS) {
    sendTelegramMessage_(message.chat.id, 'That number is outside the supported range.');
    return;
  }
  if (count === 0) {
    sendTelegramMessage_(message.chat.id, 'Please send a non-zero whole number.');
    return;
  }

  const currentTotal = getTotalForDate_(dateKey);
  if (count < 0 && currentTotal + count < 0) {
    sendTelegramMessage_(message.chat.id,
      'Correction rejected. Your total for ' + displayDate_(dateKey) +
      ' is ' + formatCount_(currentTotal) + '. This correction would make it negative.');
    return;
  }

  appendTransaction_(message, updateId, dateKey, count, messageText);
  const updatedTotal = getTotalForDate_(dateKey);
  updateDailySummary_(dateKey, updatedTotal);
  refreshDashboardDataSafely_();

  const sign = count > 0 ? '+' : '';
  sendTelegramMessage_(message.chat.id,
    'Count recorded: ' + sign + formatCount_(count) + '\n' +
    'Today (' + displayDate_(dateKey) + '): ' + formatCount_(updatedTotal));
}

function handleCommand_(message, updateId, messageText, command, dateKey) {
  const chatId = message.chat.id;

  if (command === '/start') {
    sendTelegramMessage_(chatId,
      'Welcome to your Personal Count Tracker.\n\n' +
      'Send a number such as 108 to add it, or -108 to subtract it.\n' +
      'Use /help to see all commands.');
    return;
  }

  if (command === '/help') {
    sendTelegramMessage_(chatId,
      'PERSONAL COUNT TRACKER\n\n' +
      'Send a number: 108\n' +
      'Subtract: -108\n\n' +
      '/today - today\'s total\n' +
      '/total - all-time total\n' +
      '/week - total for the last 7 days\n' +
      '/month - current month total\n' +
      '/year - current year total\n' +
      '/average - average per recorded day\n' +
      '/bestday - highest daily total\n' +
      '/streak - consecutive days with a positive total\n' +
      '/milestones - progress toward count milestones\n' +
      '/report - complete statistics summary\n' +
      '/range YYYY-MM-DD YYYY-MM-DD - date range total\n' +
      '/graph - graph for the last 7 days\n' +
      '/graph YYYY-MM-DD YYYY-MM-DD - custom graph (max 366 days)\n' +
      '/export - download all transactions as CSV\n' +
      '/export YYYY-MM-DD YYYY-MM-DD - export a date range\n' +
      '/dashboard - refresh and open your Sheets dashboard\n' +
      '/undo - reverse your latest entry today\n' +
      '/help - show this help');
    return;
  }

  if (command === '/today') {
    sendTelegramMessage_(chatId,
      'Today (' + displayDate_(dateKey) + '): ' + formatCount_(getTotalForDate_(dateKey)));
    return;
  }

  if (command === '/total') {
    sendTelegramMessage_(chatId, 'All-time total: ' + formatCount_(getAllTimeTotal_()));
    return;
  }

  if (command === '/month') {
    const monthKey = dateKey.substring(0, 7);
    sendTelegramMessage_(chatId,
      'This month (' + monthKey + '): ' + formatCount_(getTotalForMonth_(monthKey)));
    return;
  }

  if (command === '/week') {
    const startKey = addDaysToDateKey_(dateKey, -6);
    sendTelegramMessage_(chatId,
      'Last 7 days (' + displayDate_(startKey) + ' to ' + displayDate_(dateKey) + '): ' +
      formatCount_(getTotalForRange_(startKey, dateKey)));
    return;
  }

  if (command === '/year') {
    const yearKey = dateKey.substring(0, 4);
    sendTelegramMessage_(chatId,
      'This year (' + yearKey + '): ' + formatCount_(getTotalForYear_(yearKey)));
    return;
  }

  if (command === '/bestday') {
    const best = getBestDay_();
    if (!best) {
      sendTelegramMessage_(chatId, 'No recorded days yet.');
      return;
    }
    sendTelegramMessage_(chatId,
      'Highest daily total: ' + formatCount_(best.total) + '\nDate: ' + displayDate_(best.dateKey));
    return;
  }

  if (command === '/streak') {
    const streak = getCurrentStreak_(dateKey);
    sendTelegramMessage_(chatId,
      'Current streak: ' + streak.days + ' day(s)\n' +
      (streak.days ? 'Most recent streak date: ' + displayDate_(streak.endDateKey) :
        'No current consecutive positive-count days.') +
      '\nA day counts when its net daily total is greater than zero.');
    return;
  }

  if (command === '/milestones') {
    sendTelegramMessage_(chatId, getMilestoneMessage_());
    return;
  }

  if (command === '/report') {
    sendTelegramMessage_(chatId, buildReportText_(dateKey));
    return;
  }

  if (command === '/graph') {
    handleGraphCommand_(chatId, messageText, dateKey);
    return;
  }

  if (command === '/export') {
    handleExportCommand_(chatId, messageText);
    return;
  }

  if (command === '/dashboard') {
    try {
      refreshDashboard_();
      const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
      const dashboard = ss.getSheetByName(APP.DASHBOARD_SHEET);
      const url = ss.getUrl() + '#gid=' + dashboard.getSheetId();
      sendTelegramMessage_(chatId, 'Dashboard refreshed. Open it here:\n' + url);
    } catch (err) {
      Logger.log('Dashboard refresh failed: ' + (err.stack || err));
      sendTelegramMessage_(chatId, 'Could not refresh the dashboard. Check Apps Script Executions for details.');
    }
    return;
  }

  if (command === '/average') {
    const dailyMap = getDailyTotalsMap_();
    const keys = Object.keys(dailyMap);
    if (!keys.length) {
      sendTelegramMessage_(chatId, 'No recorded days yet.');
      return;
    }
    const total = keys.reduce((sum, key) => sum + Number(dailyMap[key] || 0), 0);
    const average = total / keys.length;
    sendTelegramMessage_(chatId,
      'Average per recorded day: ' + formatCount_(average) +
      '\nRecorded days: ' + keys.length);
    return;
  }

  if (command === '/range') {
    const parts = messageText.trim().split(/\s+/);
    if (parts.length !== 3) {
      sendTelegramMessage_(chatId,
        'Usage: /range YYYY-MM-DD YYYY-MM-DD\nExample: /range 2026-12-01 2026-12-19');
      return;
    }
    const startKey = parseDateKey_(parts[1]);
    const endKey = parseDateKey_(parts[2]);
    if (!startKey || !endKey || startKey > endKey) {
      sendTelegramMessage_(chatId,
        'Invalid dates. Use YYYY-MM-DD and make sure the start date is not after the end date.');
      return;
    }
    sendTelegramMessage_(chatId,
      'Total from ' + displayDate_(startKey) + ' to ' + displayDate_(endKey) +
      ': ' + formatCount_(getTotalForRange_(startKey, endKey)));
    return;
  }

  if (command === '/undo') {
    undoLatestToday_(message, updateId, dateKey);
    return;
  }

  sendTelegramMessage_(chatId, 'Unknown command. Send /help to see available commands.');
}

function undoLatestToday_(message, updateId, dateKey) {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = ss.getSheetByName(APP.TRANSACTIONS_SHEET);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    sendTelegramMessage_(message.chat.id, 'There are no entries to undo today.');
    return;
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const undoneIds = {};
  rows.forEach(row => {
    const note = String(row[5] || '');
    const match = note.match(/^UNDO_OF_UPDATE:(\d+)$/);
    if (match) undoneIds[match[1]] = true;
  });

  let target = null;
  for (let i = rows.length - 1; i >= 0; i--) {
    const row = rows[i];
    const rowDateKey = cellDateKey_(row[1]);
    const originalText = String(row[5] || '');
    const originalUpdateId = String(row[3] || '');
    if (rowDateKey === dateKey && originalText.indexOf('UNDO_OF_UPDATE:') !== 0 &&
        !undoneIds[originalUpdateId]) {
      target = { count: Number(row[2]), updateId: originalUpdateId };
      break;
    }
  }

  if (!target) {
    sendTelegramMessage_(message.chat.id, 'There are no remaining entries to undo today.');
    return;
  }

  const reverseCount = -target.count;
  appendTransaction_(message, updateId, dateKey, reverseCount,
    'UNDO_OF_UPDATE:' + target.updateId);
  const total = getTotalForDate_(dateKey);
  updateDailySummary_(dateKey, total);
  refreshDashboardDataSafely_();

  sendTelegramMessage_(message.chat.id,
    'Last entry reversed: ' + formatCount_(reverseCount) +
    '\nToday\'s total: ' + formatCount_(total));
}

function appendTransaction_(message, updateId, dateKey, count, originalText) {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = ss.getSheetByName(APP.TRANSACTIONS_SHEET);
  if (!sheet) throw new Error('Transactions sheet is missing. Run setupSheets() first.');

  const timestamp = new Date(Number(message.date) * 1000);
  const dateCell = dateObjectFromKey_(dateKey);
  const messageId = message.message_id ? String(message.message_id) : '';
  sheet.appendRow([timestamp, dateCell, count, String(updateId), messageId, originalText]);

  const row = sheet.getLastRow();
  sheet.getRange(row, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  sheet.getRange(row, 2).setNumberFormat('dd/MM/yyyy');
  sheet.getRange(row, 3).setNumberFormat('#,##0;[Red]-#,##0');
}

function updateDailySummary_(dateKey, total) {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = ss.getSheetByName(APP.DAILY_SHEET);
  if (!sheet) throw new Error('Daily_Summary sheet is missing. Run setupSheets() first.');

  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      if (cellDateKey_(values[i][0]) === dateKey) {
        sheet.getRange(i + 2, 2).setValue(total);
        sheet.getRange(i + 2, 2).setNumberFormat('#,##0;[Red]-#,##0');
        return;
      }
    }
  }

  sheet.appendRow([dateObjectFromKey_(dateKey), total]);
  const newRow = sheet.getLastRow();
  sheet.getRange(newRow, 1).setNumberFormat('dd/MM/yyyy');
  sheet.getRange(newRow, 2).setNumberFormat('#,##0;[Red]-#,##0');
  if (newRow > 2) {
    sheet.getRange(2, 1, newRow - 1, 2).sort({ column: 1, ascending: true });
  }
}

function getTotalForDate_(dateKey) {
  return getTransactionRows_().reduce((sum, row) => {
    return cellDateKey_(row[1]) === dateKey ? sum + Number(row[2] || 0) : sum;
  }, 0);
}

function getAllTimeTotal_() {
  return getTransactionRows_().reduce((sum, row) => sum + Number(row[2] || 0), 0);
}

function getTotalForMonth_(monthKey) {
  return getTransactionRows_().reduce((sum, row) => {
    return cellDateKey_(row[1]).substring(0, 7) === monthKey ? sum + Number(row[2] || 0) : sum;
  }, 0);
}

function getTotalForRange_(startKey, endKey) {
  return getTransactionRows_().reduce((sum, row) => {
    const key = cellDateKey_(row[1]);
    return key >= startKey && key <= endKey ? sum + Number(row[2] || 0) : sum;
  }, 0);
}

function getDailySummaryRows_() {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = ss.getSheetByName(APP.DAILY_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
}

function getTransactionRows_() {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = ss.getSheetByName(APP.TRANSACTIONS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
}

function transactionHasUpdateId_(updateId) {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = ss.getSheetByName(APP.TRANSACTIONS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return false;
  const ids = sheet.getRange(2, 4, sheet.getLastRow() - 1, 1).getValues();
  return ids.some(row => String(row[0]) === String(updateId));
}

/** Rebuilds the daily aggregate from the immutable transaction ledger. */
function rebuildDailySummary_() {
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = getOrCreateSheet_(ss, APP.DAILY_SHEET);
  ensureHeaders_(sheet, APP.DAILY_HEADERS);
  const map = getDailyTotalsMap_();
  const keys = Object.keys(map).sort();

  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).clearContent();
  }
  if (keys.length) {
    const values = keys.map(key => [dateObjectFromKey_(key), map[key]]);
    sheet.getRange(2, 1, values.length, 2).setValues(values);
    sheet.getRange(2, 1, values.length, 1).setNumberFormat('dd/MM/yyyy');
    sheet.getRange(2, 2, values.length, 1).setNumberFormat('#,##0;[Red]-#,##0');
  }
  sheet.setFrozenRows(1);
}

/** Public manual refresh function for the Dashboard tab. */
function refreshDashboard() {
  refreshDashboard_();
  Logger.log('Dashboard refreshed successfully.');
}

function refreshDashboard_() {
  rebuildDailySummary_();
  const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
  const sheet = getOrCreateSheet_(ss, APP.DASHBOARD_SHEET);
  sheet.getCharts().forEach(chart => sheet.removeChart(chart));
  writeDashboardData_(sheet);
  sheet.setHiddenGridlines(true);

  const dailyChart = sheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(sheet.getRange('A48:B78'))
    .setPosition(8, 1, 0, 0)
    .setOption('title', 'Daily count - last 30 days')
    .setOption('width', 650)
    .setOption('height', 320)
    .build();
  sheet.insertChart(dailyChart);

  const monthlyChart = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sheet.getRange('D48:E60'))
    .setPosition(8, 9, 0, 0)
    .setOption('title', 'Monthly count - last 12 months')
    .setOption('width', 650)
    .setOption('height', 320)
    .build();
  sheet.insertChart(monthlyChart);

  const cumulativeChart = sheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(sheet.getRange('G48:H78'))
    .setPosition(26, 1, 0, 0)
    .setOption('title', 'Cumulative count - last 30 days')
    .setOption('width', 900)
    .setOption('height', 320)
    .build();
  sheet.insertChart(cumulativeChart);
  sheet.autoResizeColumns(1, 8);
}

/** Refreshes dashboard data without rebuilding charts on every new count. */
function refreshDashboardDataSafely_() {
  try {
    const ss = SpreadsheetApp.openById(getConfig_().spreadsheetId);
    const sheet = ss.getSheetByName(APP.DASHBOARD_SHEET);
    if (sheet) writeDashboardData_(sheet);
  } catch (err) {
    // Dashboard maintenance must never prevent a transaction from being saved.
    Logger.log('Dashboard data refresh skipped: ' + (err.message || err));
  }
}

function writeDashboardData_(sheet) {
  const todayKey = Utilities.formatDate(new Date(), APP.TIME_ZONE, 'yyyy-MM-dd');
  const monthKey = todayKey.substring(0, 7);
  const yearKey = todayKey.substring(0, 4);
  const map = getDailyTotalsMap_();
  const keys = Object.keys(map);
  const allTime = keys.reduce((sum, key) => sum + Number(map[key] || 0), 0);
  const average = keys.length ? allTime / keys.length : 0;
  const best = getBestDayFromMap_(map);
  const streak = getCurrentStreakFromMap_(todayKey, map);
  const weekTotal = sumDailyMapRange_(map, addDaysToDateKey_(todayKey, -6), todayKey);
  const monthTotal = sumDailyMapMonth_(map, monthKey);
  const yearTotal = sumDailyMapYear_(map, yearKey);

  sheet.getRange('A1:H1').breakApart();
  sheet.clearContents();
  sheet.getRange('A1:H1').merge();
  sheet.getRange('A1').setValue('PERSONAL COUNT TRACKER');
  sheet.getRange('A1').setFontSize(18).setFontWeight('bold');

  sheet.getRange('A3:H5').setValues([
    ['All-time total', allTime, 'Today', Number(map[todayKey] || 0), 'This month', monthTotal, 'This year', yearTotal],
    ['Last 7 days', weekTotal, 'Average / recorded day', average, 'Best day', best ? best.total : 0, 'Current streak', streak.days],
    ['As of', displayDate_(todayKey), 'Recorded days', keys.length, 'Best-day date', best ? displayDate_(best.dateKey) : '—', 'Streak definition', 'Daily net total > 0']
  ]);
  sheet.getRange('A3:H5').setWrap(true);
  sheet.getRange('A3:H3').setFontWeight('bold');
  sheet.getRange('A4:H4').setFontWeight('bold');
  sheet.getRange('B3:B4').setNumberFormat('#,##0.##');
  sheet.getRange('D3:D4').setNumberFormat('#,##0.##');
  sheet.getRange('F3:F4').setNumberFormat('#,##0.##');
  sheet.getRange('H3:H4').setNumberFormat('#,##0.##');

  const dailyStart = addDaysToDateKey_(todayKey, -29);
  const dailyRows = [];
  let cumulative = Object.keys(map).filter(key => key < dailyStart)
    .reduce((sum, key) => sum + Number(map[key] || 0), 0);
  const cumulativeRows = [];
  for (let i = 0; i < 30; i++) {
    const key = addDaysToDateKey_(dailyStart, i);
    const value = Number(map[key] || 0);
    cumulative += value;
    dailyRows.push([displayDate_(key), value]);
    cumulativeRows.push([displayDate_(key), cumulative]);
  }

  const monthRows = [];
  const firstMonth = addMonthsToMonthKey_(monthKey, -11);
  for (let i = 0; i < 12; i++) {
    const key = addMonthsToMonthKey_(firstMonth, i);
    monthRows.push([key, sumDailyMapMonth_(map, key)]);
  }

  // Keep chart source ranges fixed so ordinary submissions only update values.
  sheet.getRange('A48:B78').clearContent();
  sheet.getRange('D48:E60').clearContent();
  sheet.getRange('G48:H78').clearContent();
  sheet.getRange('A48:B48').setValues([['Date', 'Daily count']]);
  sheet.getRange(49, 1, dailyRows.length, 2).setValues(dailyRows);
  sheet.getRange('D48:E48').setValues([['Month', 'Monthly count']]);
  sheet.getRange(49, 4, monthRows.length, 2).setValues(monthRows);
  sheet.getRange('G48:H48').setValues([['Date', 'Cumulative count']]);
  sheet.getRange(49, 7, cumulativeRows.length, 2).setValues(cumulativeRows);
  sheet.getRange('B49:B78').setNumberFormat('#,##0;[Red]-#,##0');
  sheet.getRange('E49:E60').setNumberFormat('#,##0;[Red]-#,##0');
  sheet.getRange('H49:H78').setNumberFormat('#,##0;[Red]-#,##0');
  sheet.getRange('A48:B48').setFontWeight('bold');
  sheet.getRange('D48:E48').setFontWeight('bold');
  sheet.getRange('G48:H48').setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function getDailyTotalsMap_() {
  const map = Object.create(null);
  getTransactionRows_().forEach(row => {
    const key = cellDateKey_(row[1]);
    if (!key) return;
    map[key] = Number(map[key] || 0) + Number(row[2] || 0);
  });
  return map;
}

function getTotalForYear_(yearKey) {
  const start = yearKey + '-01-01';
  const end = yearKey + '-12-31';
  return getTotalForRange_(start, end);
}

function sumDailyMapRange_(map, startKey, endKey) {
  return Object.keys(map).reduce((sum, key) => {
    return key >= startKey && key <= endKey ? sum + Number(map[key] || 0) : sum;
  }, 0);
}

function sumDailyMapMonth_(map, monthKey) {
  return Object.keys(map).reduce((sum, key) => {
    return key.substring(0, 7) === monthKey ? sum + Number(map[key] || 0) : sum;
  }, 0);
}

function sumDailyMapYear_(map, yearKey) {
  return Object.keys(map).reduce((sum, key) => {
    return key.substring(0, 4) === yearKey ? sum + Number(map[key] || 0) : sum;
  }, 0);
}

function getBestDay_() {
  return getBestDayFromMap_(getDailyTotalsMap_());
}

function getBestDayFromMap_(map) {
  const keys = Object.keys(map);
  if (!keys.length) return null;
  let best = null;
  keys.forEach(key => {
    const value = Number(map[key] || 0);
    if (!best || value > best.total) best = { dateKey: key, total: value };
  });
  return best;
}

function getCurrentStreak_(todayKey) {
  return getCurrentStreakFromMap_(todayKey, getDailyTotalsMap_());
}

function getCurrentStreakFromMap_(todayKey, map) {
  let cursor = Number(map[todayKey] || 0) > 0 ? todayKey : addDaysToDateKey_(todayKey, -1);
  const endDateKey = cursor;
  let days = 0;
  // The guard prevents an unbounded loop if the ledger spans many years.
  while (days < 3650 && Number(map[cursor] || 0) > 0) {
    days++;
    cursor = addDaysToDateKey_(cursor, -1);
  }
  return { days: days, endDateKey: days ? endDateKey : '' };
}

function getMilestoneMessage_() {
  const total = getAllTimeTotal_();
  const milestones = [10000, 50000, 100000, 250000, 500000, 1000000, 2000000, 5000000, 10000000];
  let next = milestones.find(value => value > total);
  if (!next) next = (Math.floor(Math.max(0, total) / 10000000) + 1) * 10000000;
  const previous = milestones.filter(value => value <= total).pop() || 0;
  const progress = next > previous ? Math.max(0, Math.min(100, ((total - previous) / (next - previous)) * 100)) : 0;
  return 'All-time total: ' + formatCount_(total) +
    '\nLast milestone reached: ' + (previous ? formatCount_(previous) : 'Not yet') +
    '\nNext milestone: ' + formatCount_(next) +
    '\nProgress to next milestone: ' + progress.toFixed(1) + '% (' +
    formatCount_(Math.max(0, next - total)) + ' remaining)';
}

function buildReportText_(todayKey) {
  const map = getDailyTotalsMap_();
  const keys = Object.keys(map);
  const total = keys.reduce((sum, key) => sum + Number(map[key] || 0), 0);
  const average = keys.length ? total / keys.length : 0;
  const best = getBestDayFromMap_(map);
  const streak = getCurrentStreakFromMap_(todayKey, map);
  const weekStart = addDaysToDateKey_(todayKey, -6);
  const monthKey = todayKey.substring(0, 7);
  const yearKey = todayKey.substring(0, 4);

  return 'PERSONAL COUNT REPORT\n' +
    'As of: ' + displayDate_(todayKey) + '\n\n' +
    'Today: ' + formatCount_(Number(map[todayKey] || 0)) + '\n' +
    'Last 7 days: ' + formatCount_(getTotalForRange_(weekStart, todayKey)) + '\n' +
    'This month: ' + formatCount_(getTotalForMonth_(monthKey)) + '\n' +
    'This year: ' + formatCount_(getTotalForYear_(yearKey)) + '\n' +
    'All-time: ' + formatCount_(total) + '\n' +
    'Average per recorded day: ' + formatCount_(average) + '\n' +
    'Recorded days: ' + keys.length + '\n' +
    'Best day: ' + (best ? formatCount_(best.total) + ' on ' + displayDate_(best.dateKey) : 'No data') + '\n' +
    'Current streak: ' + streak.days + ' day(s)';
}

function handleGraphCommand_(chatId, messageText, todayKey) {
  const parts = messageText.trim().split(/\s+/);
  let startKey;
  let endKey = todayKey;
  if (parts.length === 1) {
    startKey = addDaysToDateKey_(todayKey, -6);
  } else if (parts.length === 3) {
    startKey = parseDateKey_(parts[1]);
    endKey = parseDateKey_(parts[2]);
  } else {
    sendTelegramMessage_(chatId,
      'Usage: /graph\nOr: /graph YYYY-MM-DD YYYY-MM-DD');
    return;
  }

  if (!startKey || !endKey || startKey > endKey) {
    sendTelegramMessage_(chatId, 'Invalid date range. Use YYYY-MM-DD and ensure the start date is not after the end date.');
    return;
  }
  const dayCount = daysBetweenDateKeys_(startKey, endKey) + 1;
  if (dayCount > APP.MAX_GRAPH_DAYS) {
    sendTelegramMessage_(chatId, 'Graph range is limited to ' + APP.MAX_GRAPH_DAYS + ' days. Please choose a shorter range.');
    return;
  }

  try {
    const map = getDailyTotalsMap_();
    const data = Charts.newDataTable()
    .addColumn(Charts.ColumnType.STRING, 'Date')
    .addColumn(Charts.ColumnType.NUMBER, 'Count');
  for (let i = 0; i < dayCount; i++) {
    const key = addDaysToDateKey_(startKey, i);
    data.addRow([displayDate_(key), Number(map[key] || 0)]);
  }
  const chart = Charts.newLineChart()
    .setDataTable(data.build())
    .setTitle('Daily count: ' + displayDate_(startKey) + ' to ' + displayDate_(endKey))
    .setXAxisTitle('Date')
    .setYAxisTitle('Count')
    .setDimensions(1000, 600)
    .build();
    const blob = chart.getAs('image/png').setName('count-graph.png');
    telegramSendPhoto_(chatId, blob,
      'Daily count from ' + displayDate_(startKey) + ' to ' + displayDate_(endKey));
  } catch (err) {
    Logger.log('Graph generation failed: ' + (err.stack || err));
    sendTelegramMessage_(chatId, 'Could not generate the graph. Check Apps Script Executions for details.');
  }
}

function handleExportCommand_(chatId, messageText) {
  const parts = messageText.trim().split(/\s+/);
  let startKey = null;
  let endKey = null;
  if (parts.length === 3) {
    startKey = parseDateKey_(parts[1]);
    endKey = parseDateKey_(parts[2]);
    if (!startKey || !endKey || startKey > endKey) {
      sendTelegramMessage_(chatId, 'Usage: /export YYYY-MM-DD YYYY-MM-DD');
      return;
    }
  } else if (parts.length !== 1) {
    sendTelegramMessage_(chatId, 'Usage: /export\nOr: /export YYYY-MM-DD YYYY-MM-DD');
    return;
  }

  try {
    const rows = getTransactionRows_().filter(row => {
      const key = cellDateKey_(row[1]);
      return key && (!startKey || (key >= startKey && key <= endKey));
    });
    const csv = [['Timestamp (Asia/Kolkata)', 'Date', 'Count', 'Telegram Update ID', 'Telegram Message ID', 'Original Message']]
      .concat(rows.map(row => [
        row[0] instanceof Date ? Utilities.formatDate(row[0], APP.TIME_ZONE, 'yyyy-MM-dd HH:mm:ss') : String(row[0] || ''),
        cellDateKey_(row[1]), Number(row[2] || 0), String(row[3] || ''), String(row[4] || ''), String(row[5] || '')
      ]))
      .map(row => row.map(csvEscape_).join(','))
      .join('\r\n');
    const filename = startKey ? 'count-transactions-' + startKey + '-to-' + endKey + '.csv' : 'count-transactions-all.csv';
    const blob = Utilities.newBlob(csv, 'text/csv', filename);
    telegramSendDocument_(chatId, blob,
      'Transaction export: ' + rows.length + ' record(s)' + (startKey ? ' from ' + displayDate_(startKey) + ' to ' + displayDate_(endKey) : ' (all dates)'));
  } catch (err) {
    Logger.log('CSV export failed: ' + (err.stack || err));
    sendTelegramMessage_(chatId, 'Could not create the CSV export. Check Apps Script Executions for details.');
  }
}

function csvEscape_(value) {
  const text = String(value === null || value === undefined ? '' : value);
  return '"' + text.replace(/"/g, '""') + '"';
}

function telegramSendPhoto_(chatId, blob, caption) {
  telegramMultipartApi_('sendPhoto', {
    chat_id: String(chatId),
    caption: String(caption || ''),
    photo: blob
  });
}

function telegramSendDocument_(chatId, blob, caption) {
  telegramMultipartApi_('sendDocument', {
    chat_id: String(chatId),
    caption: String(caption || ''),
    document: blob
  });
}

function telegramMultipartApi_(method, payload) {
  const cfg = getConfig_();
  const url = 'https://api.telegram.org/bot' + cfg.botToken + '/' + method;
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    payload: payload,
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  const body = response.getContentText();
  let parsed;
  try {
    parsed = JSON.parse(body);
  } catch (err) {
    throw new Error('Telegram file API returned non-JSON response (HTTP ' + status + ').');
  }
  if (status < 200 || status >= 300 || !parsed.ok) {
    throw new Error('Telegram file API error: ' + (parsed.description || body));
  }
  return parsed;
}

function addDaysToDateKey_(dateKey, offset) {
  const parts = dateKey.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + offset));
  return Utilities.formatDate(date, 'UTC', 'yyyy-MM-dd');
}

function addMonthsToMonthKey_(monthKey, offset) {
  const parts = monthKey.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1 + offset, 1));
  return Utilities.formatDate(date, 'UTC', 'yyyy-MM');
}

function daysBetweenDateKeys_(startKey, endKey) {
  const start = Date.parse(startKey + 'T00:00:00Z');
  const end = Date.parse(endKey + 'T00:00:00Z');
  return Math.round((end - start) / 86400000);
}

function sendTelegramMessage_(chatId, text) {
  try {
    telegramApi_('sendMessage', { chat_id: Number(chatId), text: String(text) });
  } catch (err) {
    // The count is already saved. Log delivery errors so the data is not lost.
    Logger.log('Telegram sendMessage failed: ' + err.message);
  }
}

function telegramApi_(method, payload) {
  const cfg = getConfig_();
  const url = 'https://api.telegram.org/bot' + cfg.botToken + '/' + method;
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload || {}),
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  const body = response.getContentText();
  let parsed;
  try {
    parsed = JSON.parse(body);
  } catch (err) {
    throw new Error('Telegram API returned non-JSON response (HTTP ' + status + ').');
  }
  if (status < 200 || status >= 300 || !parsed.ok) {
    throw new Error('Telegram API error: ' + (parsed.description || body));
  }
  return parsed;
}

function getConfig_() {
  const p = PropertiesService.getScriptProperties();
  const cfg = {
    botToken: p.getProperty('BOT_TOKEN'),
    spreadsheetId: p.getProperty('SPREADSHEET_ID'),
    ownerUserId: p.getProperty('OWNER_USER_ID'),
    ownerChatId: p.getProperty('OWNER_CHAT_ID')
  };
  const missing = Object.keys(cfg).filter(key => !cfg[key]);
  if (missing.length) {
    throw new Error('Missing Script Properties: ' + missing.join(', '));
  }
  return cfg;
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function ensureHeaders_(sheet, headers) {
  const actual = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  const empty = actual.every(value => value === '');
  if (empty) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else if (headers.some((header, index) => String(actual[index]) !== header)) {
    throw new Error('Unexpected headers in sheet "' + sheet.getName() + '". Expected: ' + headers.join(', '));
  }
}

function dateKeyFromUnix_(unixSeconds) {
  return Utilities.formatDate(new Date(Number(unixSeconds) * 1000), APP.TIME_ZONE, 'yyyy-MM-dd');
}

function dateObjectFromKey_(dateKey) {
  const parts = dateKey.split('-').map(Number);
  // Noon UTC avoids date rollover for the Asia/Kolkata spreadsheet time zone.
  return new Date(Date.UTC(parts[0], parts[1] - 1, parts[2], 12, 0, 0));
}

function cellDateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, APP.TIME_ZONE, 'yyyy-MM-dd');
  }
  if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  return '';
}

function parseDateKey_(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const parts = value.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  if (date.getUTCFullYear() !== parts[0] ||
      date.getUTCMonth() !== parts[1] - 1 ||
      date.getUTCDate() !== parts[2]) return null;
  return value;
}

function displayDate_(dateKey) {
  const parts = dateKey.split('-');
  return parts[2] + '/' + parts[1] + '/' + parts[0];
}

function formatCount_(number) {
  return Number(number || 0).toLocaleString('en-IN', { maximumFractionDigits: 2 });
}
