/**
 * Massage Package Tracker & SMS Automation (Google Sheets + Mobile Web Panel + Apple Shortcuts)
 *
 * Features:
 * - Built-in mobile-friendly Web App panel (Add to iPhone Home Screen).
 * - Multi-service combo logging in ONE tap & ONE combined SMS
 *   (e.g., Her + His, Her + Facial, His + Facial, All 3, or any single service).
 * - Full Apple Shortcuts JSON API support (including silent daily 2-month & 1-month SMS reminders).
 * - Default starter package pre-configured for Olga: 8 Her Body + 8 His Body + 6 Facial (6-month validity).
 * - Strict append-only Visit Log with sequential Ref # numbers & combo-aware VOID audit trail.
 * - Calendar-safe date arithmetic (immune to DST and timezone drift).
 * - Atomic duplicate tap protection (default 3 minutes per package + slot).
 */

var SHEET_PACKAGES = 'Packages';
var SHEET_LOG = 'Visit Log';
var SHEET_SETTINGS = 'Settings';

// Column indices (1-based) for Packages sheet
var P_COL = {
  ID: 1,
  CLIENT: 2,
  PHONE: 3,
  START_DATE: 4,
  EXP_DATE: 5,
  S1_NAME: 6,
  S1_TOTAL: 7,
  S1_USED: 8,
  S1_LEFT: 9,
  S2_NAME: 10,
  S2_TOTAL: 11,
  S2_USED: 12,
  S2_LEFT: 13,
  S3_NAME: 14,
  S3_TOTAL: 15,
  S3_USED: 16,
  S3_LEFT: 17,
  STATUS: 18,
  REM_2M: 19,
  REM_1M: 20,
  NOTES: 21
};

// Column indices (1-based) for Visit Log sheet
var L_COL = {
  REF: 1,
  PKG_ID: 2,
  TIMESTAMP: 3,
  CLIENT: 4,
  SLOT_NUM: 5,
  EVENT: 6,
  SESSION_NUM: 7,
  BALANCE: 8,
  EXPIRES: 9,
  STATUS: 10,
  PHONE: 11,
  NOTES: 12
};

// ============================================================================
// SPREADSHEET MENU & ONE-CLICK SETUP
// ============================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Massage Tracker')
    .addItem('1. Setup / Repair Sheet', 'setupSpreadsheet')
    .addItem('2. Show Token & iPhone Link', 'showTokenDialog')
    .addItem('3. Preview Due Reminders (Dry Run)', 'previewRemindersDialog')
    .addItem('4. Enable Daily Email Reminder Check', 'enableDailyEmailCheckTrigger')
    .addToUi();
}

function setupSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone() || 'America/Los_Angeles';

  // 1. Settings sheet
  var settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
  }
  if (settingsSheet.getLastRow() === 0) {
    var token = generateToken_(24);
    var settingsData = [
      ['Setting', 'Value', 'Description'],
      ['Secret Token', token, 'Auto-generated security key used by your iPhone panel and Shortcuts'],
      ['Therapist / Studio Name', '', 'Optional signature added at the end of SMS (e.g. Daryna)'],
      ['Duplicate Lock (minutes)', 3, 'Blocks accidental double-tap on the same service within X minutes'],
      ['Package Duration (months)', 6, 'Default validity period from Start Date'],
      ['First Reminder (months before)', 2, 'Send first expiration reminder this many months before expiry'],
      ['Second Reminder (months before)', 1, 'Send second expiration reminder this many months before expiry'],
      ['Email Copy For Reminders', '', 'Optional: therapist email for reminder alerts/copies'],
      ['Timezone', tz, 'Timezone used for SMS dates and logs'],
      ['Web App URL', '', 'Paste your deployed /exec URL here to auto-build the iPhone link below'],
      ['iPhone Panel Link', '=IF(B10="","Deploy Web App first, then paste URL in B10",B10&"?token="&B2)', 'Open this link in Safari on iPhone -> Share -> Add to Home Screen']
    ];
    settingsSheet.getRange(1, 1, settingsData.length, 3).setValues(settingsData);
    styleHeader_(settingsSheet, 3);
    settingsSheet.setColumnWidth(1, 240);
    settingsSheet.setColumnWidth(2, 340);
    settingsSheet.setColumnWidth(3, 440);
    settingsSheet.setFrozenRows(1);
    settingsSheet.getRange(11, 1, 1, 2).setBackground('#e3f2fd').setFontWeight('bold');
  }

  // 2. Packages sheet
  var pkgSheet = ss.getSheetByName(SHEET_PACKAGES);
  if (!pkgSheet) {
    pkgSheet = ss.insertSheet(SHEET_PACKAGES);
  }
  var pkgHeaders = [
    'Package ID', 'Client Name', 'Phone (SMS)', 'Start Date', 'Expiration Date',
    'Slot 1 Name', 'Slot 1 Total', 'Slot 1 Used', 'Slot 1 Left',
    'Slot 2 Name', 'Slot 2 Total', 'Slot 2 Used', 'Slot 2 Left',
    'Slot 3 Name', 'Slot 3 Total', 'Slot 3 Used', 'Slot 3 Left',
    'Status', '2-Mo Reminder Sent', '1-Mo Reminder Sent', 'Notes'
  ];
  if (pkgSheet.getLastRow() === 0) {
    pkgSheet.getRange(1, 1, 1, pkgHeaders.length).setValues([pkgHeaders]);
    styleHeader_(pkgSheet, pkgHeaders.length);
    pkgSheet.setFrozenRows(1);

    // Format phone column as Plain Text so "+1..." is never treated as a formula
    pkgSheet.getRange(2, P_COL.PHONE, 200, 1).setNumberFormat('@');
    pkgSheet.getRange(2, P_COL.START_DATE, 200, 2).setNumberFormat('yyyy-mm-dd');
    pkgSheet.getRange(2, P_COL.REM_2M, 200, 2).setNumberFormat('yyyy-mm-dd');

    // Starter package pre-configured for Olga (8 Her Body + 8 His Body + 6 Facial)
    var todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    pkgSheet.getRange(2, 1, 1, pkgHeaders.length).setValues([[
      'PKG-001',
      'Olga',
      '+15550000000',
      todayStr,
      '=IF(D2="","",EDATE(D2,VLOOKUP("Package Duration (months)",Settings!$A:$B,2,FALSE)))',
      'Her Body Massage', 8,
      '=IF(A2="","",COUNTIFS(\'Visit Log\'!$B:$B,A2,\'Visit Log\'!$E:$E,1,\'Visit Log\'!$J:$J,"ACTIVE"))',
      '=IF(A2="","",MAX(0,G2-H2))',
      'His Body Massage', 8,
      '=IF(A2="","",COUNTIFS(\'Visit Log\'!$B:$B,A2,\'Visit Log\'!$E:$E,2,\'Visit Log\'!$J:$J,"ACTIVE"))',
      '=IF(A2="","",MAX(0,K2-L2))',
      'Facial Massage', 6,
      '=IF(A2="","",COUNTIFS(\'Visit Log\'!$B:$B,A2,\'Visit Log\'!$E:$E,3,\'Visit Log\'!$J:$J,"ACTIVE"))',
      '=IF(A2="","",MAX(0,O2-P2))',
      'Active',
      '',
      '',
      'Replace Phone (C2) with client phone number (or your own for testing first)'
    ]]);

    // Copy formulas down 20 rows so adding future clients is instant
    for (var r = 3; r <= 20; r++) {
      pkgSheet.getRange(r, P_COL.EXP_DATE).setFormula('=IF(D' + r + '="","",EDATE(D' + r + ',VLOOKUP("Package Duration (months)",Settings!$A:$B,2,FALSE)))');
      pkgSheet.getRange(r, P_COL.S1_USED).setFormula('=IF(A' + r + '="","",COUNTIFS(\'Visit Log\'!$B:$B,A' + r + ',\'Visit Log\'!$E:$E,1,\'Visit Log\'!$J:$J,"ACTIVE"))');
      pkgSheet.getRange(r, P_COL.S1_LEFT).setFormula('=IF(A' + r + '="","",MAX(0,G' + r + '-H' + r + '))');
      pkgSheet.getRange(r, P_COL.S2_USED).setFormula('=IF(A' + r + '="","",COUNTIFS(\'Visit Log\'!$B:$B,A' + r + ',\'Visit Log\'!$E:$E,2,\'Visit Log\'!$J:$J,"ACTIVE"))');
      pkgSheet.getRange(r, P_COL.S2_LEFT).setFormula('=IF(A' + r + '="","",MAX(0,K' + r + '-L' + r + '))');
      pkgSheet.getRange(r, P_COL.S3_USED).setFormula('=IF(A' + r + '="","",COUNTIFS(\'Visit Log\'!$B:$B,A' + r + ',\'Visit Log\'!$E:$E,3,\'Visit Log\'!$J:$J,"ACTIVE"))');
      pkgSheet.getRange(r, P_COL.S3_LEFT).setFormula('=IF(A' + r + '="","",MAX(0,O' + r + '-P' + r + '))');
    }

    var statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Active', 'Paused', 'Completed', 'Expired'], true)
      .build();
    pkgSheet.getRange(2, P_COL.STATUS, 50, 1).setDataValidation(statusRule);

    pkgSheet.getRange(2, P_COL.S1_LEFT, 50, 1).setBackground('#e8f5e9');
    pkgSheet.getRange(2, P_COL.S2_LEFT, 50, 1).setBackground('#e8f5e9');
    pkgSheet.getRange(2, P_COL.S3_LEFT, 50, 1).setBackground('#e8f5e9');
    pkgSheet.autoResizeColumns(1, pkgHeaders.length);
  }

  // 3. Visit Log sheet
  var logSheet = ss.getSheetByName(SHEET_LOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOG);
  }
  var logHeaders = [
    'Ref #', 'Package ID', 'Timestamp', 'Client Name', 'Slot #',
    'Service / Event', 'Session #', 'Balance Snapshot', 'Expires',
    'Status', 'Phone', 'Notes'
  ];
  if (logSheet.getLastRow() === 0) {
    logSheet.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);
    styleHeader_(logSheet, logHeaders.length);
    logSheet.setFrozenRows(1);
    logSheet.getRange(2, L_COL.PHONE, 500, 1).setNumberFormat('@');
    logSheet.getRange(2, L_COL.TIMESTAMP, 500, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

    var logStatusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['ACTIVE', 'VOID', 'SENT'], true)
      .build();
    logSheet.getRange(2, L_COL.STATUS, 500, 1).setDataValidation(logStatusRule);
    logSheet.autoResizeColumns(1, logHeaders.length);
  }

  // Remove default empty "Sheet1" if we created the 3 tabs cleanly
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 3 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }
}

function showTokenDialog() {
  var settings = getSettings_();
  var ui = SpreadsheetApp.getUi();
  var linkLine = settings.webAppUrl
    ? ('\n\niPhone Panel Link:\n' + settings.webAppUrl + '?token=' + settings.token)
    : '\n\n(Paste your deployed Web App URL into Settings!B10 to generate the clickable iPhone Panel Link.)';
  ui.alert(
    'Shortcut Token & iPhone Link',
    'Secret Token:\n' + settings.token + linkLine,
    ui.ButtonSet.OK
  );
}

function previewRemindersDialog() {
  var res = processReminders_(new Date(), true);
  var ui = SpreadsheetApp.getUi();
  if (!res.reminders.length) {
    ui.alert('Reminders Dry Run', 'No reminders are due today.', ui.ButtonSet.OK);
    return;
  }
  var lines = res.reminders.map(function (r) {
    return r.package_id + ' (' + r.type + ') -> ' + r.phone + '\n' + r.message;
  });
  ui.alert('Reminders Due Today (' + res.reminders.length + ')', lines.join('\n\n---\n\n'), ui.ButtonSet.OK);
}

function enableDailyEmailCheckTrigger() {
  var settings = getSettings_();
  var ui = SpreadsheetApp.getUi();
  if (!settings.emailCopy) {
    ui.alert(
      'Email Not Set',
      'First enter your email address in Settings -> "Email Copy For Reminders" (cell B8), then run this again.',
      ui.ButtonSet.OK
    );
    return;
  }
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'dailyEmailReminderCheck') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('dailyEmailReminderCheck')
    .timeBased()
    .everyDays(1)
    .atHour(10)
    .create();

  ui.alert(
    'Daily Email Check Enabled',
    'Every day around 10 AM, Google will check for due 2-month / 1-month reminders and email ' +
      settings.emailCopy + ' if any client reminder has not been sent yet.',
    ui.ButtonSet.OK
  );
}

function dailyEmailReminderCheck() {
  var settings = getSettings_();
  if (!settings.emailCopy) return;
  // Dry run so we do not mark reminders as sent before the SMS is actually dispatched
  var res = processReminders_(new Date(), true);
  if (!res.reminders.length) return;

  var bodyLines = [
    'The following massage package reminder SMS messages are due today:',
    ''
  ];
  res.reminders.forEach(function (r) {
    bodyLines.push('Client: ' + r.client + ' (' + r.package_id + ') | Phone: ' + r.phone + ' | Type: ' + r.type);
    bodyLines.push('---');
    bodyLines.push(r.message);
    bodyLines.push('');
  });
  if (settings.webAppUrl) {
    bodyLines.push('Open your iPhone Panel to send in one tap: ' + settings.webAppUrl + '?token=' + settings.token);
  }
  MailApp.sendEmail(
    settings.emailCopy,
    'Massage Package Reminder Due Today (' + res.reminders.length + ')',
    bodyLines.join('\n')
  );
}

// ============================================================================
// WEB APP ENTRYPOINTS (MOBILE PANEL + APPLE SHORTCUTS JSON API)
// ============================================================================

function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var hasApiCall = Boolean(params.action || params.cmd);
  if (hasApiCall) {
    return jsonResponse_(handleRequest_(params, new Date()));
  }
  return renderMobileApp_(String(params.token || '').trim());
}

function doPost(e) {
  var params = {};
  if (e && e.parameter) {
    for (var k in e.parameter) {
      params[k] = e.parameter[k];
    }
  }
  if (e && e.postData && e.postData.contents) {
    try {
      var parsed = JSON.parse(e.postData.contents);
      if (parsed && typeof parsed === 'object') {
        for (var key in parsed) {
          params[key] = parsed[key];
        }
      }
    } catch (err) {
      return jsonResponse_({
        ok: 'no',
        send_sms: 'no',
        alert: 'Invalid JSON request body.'
      });
    }
  }
  return jsonResponse_(handleRequest_(params, new Date()));
}

// Called directly from the Mobile Web Panel via google.script.run
function webGetState(token) {
  var settings = getSettings_();
  if (!settings.token || String(token || '').trim() !== settings.token) {
    return { ok: 'no', alert: 'Invalid or missing Secret Token.' };
  }
  var now = new Date();
  var packages = getPackages_(now).filter(function (p) {
    return p.status === 'Active';
  });
  var lastActiveMap = getLastActiveVisitMap_();
  var dueReminders = processReminders_(now, true).reminders;
  var dueByPkg = {};
  dueReminders.forEach(function (r) {
    dueByPkg[r.package_id] = r;
  });

  var pkgCards = packages.map(function (p) {
    return {
      id: p.id,
      client: p.client,
      phone: p.phone,
      startStr: formatHumanDate_(p.startDate, settings.tz),
      expStr: formatHumanDate_(p.expDate, settings.tz),
      isExpired: p.isExpired,
      slots: p.slots.filter(function (s) { return s.total > 0; }),
      lastVisit: lastActiveMap[p.id] || null,
      dueReminder: dueByPkg[p.id] || null
    };
  });

  return {
    ok: 'yes',
    studioName: settings.studioName || 'Massage Package Tracker',
    packages: pkgCards,
    recentLogs: getRecentLogs_(8, settings.tz)
  };
}

function webExecute(token, cmd) {
  return handleRequest_({ token: token, cmd: cmd }, new Date());
}

function handleRequest_(params, now) {
  var settings = getSettings_();
  var providedToken = String(params.token || '').trim();
  if (!settings.token || providedToken !== settings.token) {
    return {
      ok: 'no',
      send_sms: 'no',
      alert: 'Unauthorized: Secret Token does not match Settings.'
    };
  }

  var action = String(params.action || '').trim().toLowerCase();
  var cmd = String(params.cmd || '').trim();

  if (action === 'menu') {
    return buildMenu_(now);
  }

  if (action === 'reminders') {
    var dryRun = String(params.dry_run || '') === '1';
    return withLock_(function () {
      return processReminders_(now, dryRun);
    });
  }

  if (cmd) {
    var parts = cmd.split('|');
    var op = parts[0];
    var pkgId = parts[1] || '';
    var slotParam = parts[2] || '';

    return withLock_(function () {
      if (op === 'log') {
        var slotNums = parseSlotNums_(slotParam);
        return logSessions_(pkgId, slotNums, now);
      }
      if (op === 'welcome') {
        return sendWelcome_(pkgId, now);
      }
      if (op === 'balance') {
        return sendBalance_(pkgId, now);
      }
      if (op === 'undo') {
        return undoLastSession_(pkgId, now);
      }
      if (op === 'send_due_reminder') {
        return sendDueReminderForPackage_(pkgId, now);
      }
      return {
        ok: 'no',
        send_sms: 'no',
        alert: 'Unknown command: ' + cmd
      };
    });
  }

  return {
    ok: 'no',
    send_sms: 'no',
    alert: 'Missing action or cmd parameter.'
  };
}

// ============================================================================
// CORE ACTIONS
// ============================================================================

function buildMenu_(now) {
  var packages = getPackages_(now);
  var activePackages = packages.filter(function (p) {
    return p.status === 'Active';
  });

  if (!activePackages.length) {
    return {
      ok: 'no',
      send_sms: 'no',
      items: [],
      map: {},
      alert: 'No active packages found in the Packages tab.'
    };
  }

  var lastActiveByPkg = getLastActiveVisitMap_();
  var multi = activePackages.length > 1;
  var items = [];
  var map = {};

  activePackages.forEach(function (pkg) {
    var prefix = multi ? (pkg.client + ' (' + pkg.id + '): ') : '';

    // Single services
    pkg.slots.forEach(function (slot) {
      if (slot.total > 0) {
        var label;
        if (pkg.isExpired) {
          label = prefix + slot.name + ' (EXPIRED)';
        } else if (slot.left > 0) {
          label = prefix + 'Log: ' + slot.name + ' (' + slot.left + '/' + slot.total + ' left)';
        } else {
          label = prefix + slot.name + ' (0/' + slot.total + ' done)';
        }
        items.push(label);
        map[label] = 'log|' + pkg.id + '|' + slot.num;
      }
    });

    // Multi-service combo shortcuts (only for non-expired packages with 2+ available slots)
    if (!pkg.isExpired) {
      var avail = pkg.slots.filter(function (s) { return s.total > 0 && s.left > 0; });
      if (avail.length >= 2) {
        var combos = buildSlotCombos_(avail);
        combos.forEach(function (combo) {
          var comboLabel = prefix + 'Log Combo: ' + combo.label;
          items.push(comboLabel);
          map[comboLabel] = 'log|' + pkg.id + '|' + combo.nums.join(',');
        });
      }
    }

    var balLabel = prefix + 'Send Balance Summary';
    items.push(balLabel);
    map[balLabel] = 'balance|' + pkg.id + '|0';

    var welLabel = prefix + 'Send Welcome & 6-Mo Terms';
    items.push(welLabel);
    map[welLabel] = 'welcome|' + pkg.id + '|0';

    var lastVisit = lastActiveByPkg[pkg.id];
    if (lastVisit) {
      var undoLabel = prefix + 'Undo Last (' + lastVisit.label + ': ' + lastVisit.service + ')';
      items.push(undoLabel);
      map[undoLabel] = 'undo|' + pkg.id + '|0';
    }
  });

  return {
    ok: 'yes',
    items: items,
    map: map
  };
}

function logSessions_(pkgId, slotNums, now) {
  var settings = getSettings_();
  var pkg = findPackageById_(pkgId, now);
  if (!pkg) {
    return { ok: 'no', send_sms: 'no', alert: 'Package not found: ' + pkgId };
  }
  if (pkg.status !== 'Active') {
    return { ok: 'no', send_sms: 'no', alert: 'Package ' + pkg.id + ' is currently ' + pkg.status + '.' };
  }
  if (!pkg.phone) {
    return { ok: 'no', send_sms: 'no', alert: 'No phone number set for ' + pkg.client + ' (' + pkg.id + ').' };
  }
  if (pkg.isExpired) {
    return {
      ok: 'no',
      send_sms: 'no',
      alert: 'Package expired on ' + formatHumanDate_(pkg.expDate, settings.tz) + '. Update Expiration Date in the sheet if you want to extend it.'
    };
  }
  if (!slotNums || !slotNums.length) {
    return { ok: 'no', send_sms: 'no', alert: 'Invalid service slot selected.' };
  }

  // Atomic validation BEFORE writing a single row: all selected slots must exist, have balance, and pass duplicate lock
  var selectedSlots = [];
  for (var i = 0; i < slotNums.length; i++) {
    var num = slotNums[i];
    var slot = pkg.slots.filter(function (s) { return s.num === num; })[0];
    if (!slot || slot.total <= 0) {
      return { ok: 'no', send_sms: 'no', alert: 'Invalid service slot selected.' };
    }
    if (slot.left <= 0) {
      return {
        ok: 'no',
        send_sms: 'no',
        alert: 'No sessions remaining for ' + slot.name + ' (' + slot.used + '/' + slot.total + ' used).'
      };
    }
    var dupCheck = findRecentDuplicate_(pkg.id, slot.num, now, settings.dupMinutes);
    if (dupCheck) {
      return {
        ok: 'no',
        send_sms: 'no',
        alert: 'Duplicate blocked: ' + slot.name + ' was already logged ' + dupCheck.minutesAgo +
          ' min ago (' + dupCheck.ref + '). Wait ' + settings.dupMinutes + ' min or check Visit Log.'
      };
    }
    selectedSlots.push(slot);
  }

  // Compute updated balances deterministically across all selected slots
  var selectedMap = {};
  selectedSlots.forEach(function (s) { selectedMap[s.num] = true; });
  var updatedSlots = pkg.slots.map(function (s) {
    if (selectedMap[s.num]) {
      var u = s.used + 1;
      return { num: s.num, name: s.name, total: s.total, used: u, left: s.total - u };
    }
    return s;
  });

  var updatedByNum = {};
  updatedSlots.forEach(function (s) { updatedByNum[s.num] = s; });

  var startRefNum = nextLogRefNum_();
  var refs = selectedSlots.map(function (_s, idx) {
    return formatRefNum_(startRefNum + idx);
  });
  var comboNote = selectedSlots.length > 1 ? ('Combo: ' + refs.join('+')) : '';
  var snapshot = formatSnapshot_(updatedSlots);
  var expStr = formatHumanDate_(pkg.expDate, settings.tz);

  var rowsToWrite = selectedSlots.map(function (s, idx) {
    var updated = updatedByNum[s.num];
    return [
      refs[idx],
      pkg.id,
      now,
      pkg.client,
      s.num,
      s.name,
      updated.used + ' of ' + s.total,
      snapshot,
      expStr,
      'ACTIVE',
      pkg.phone,
      comboNote
    ];
  });

  var logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
  var insertRow = logSheet.getLastRow() + 1;
  var needRows = insertRow + rowsToWrite.length - 1;
  if (logSheet.getMaxRows && needRows > logSheet.getMaxRows()) {
    logSheet.insertRowsAfter(logSheet.getMaxRows(), needRows - logSheet.getMaxRows());
  }
  logSheet.getRange(insertRow, 1, rowsToWrite.length, 12).setValues(rowsToWrite);
  SpreadsheetApp.flush();

  var totalLeft = sumLeft_(updatedSlots);
  var visitDateStr = Utilities.formatDate(now, settings.tz, 'MMM d, yyyy') +
    ' at ' + Utilities.formatDate(now, settings.tz, 'h:mm a');

  var lines = [
    'Hi ' + pkg.client + '! Thank you for your visit today.',
    ''
  ];

  if (selectedSlots.length === 1) {
    var singleSlot = updatedByNum[selectedSlots[0].num];
    lines.push('Session recorded: ' + singleSlot.name + ' (#' + singleSlot.used + ' of ' + singleSlot.total + ')');
  } else {
    lines.push('Sessions recorded:');
    selectedSlots.forEach(function (s) {
      var u = updatedByNum[s.num];
      lines.push('• ' + u.name + ' (#' + u.used + ' of ' + u.total + ')');
    });
  }

  lines.push('Date: ' + visitDateStr);
  lines.push('Ref: ' + refs.join(', '));
  lines.push('');
  lines.push('Remaining balance:');

  updatedSlots.forEach(function (s) {
    if (s.total > 0) {
      var suffix = s.left === 0 ? ' (completed)' : '';
      lines.push('• ' + s.name + ': ' + s.left + ' of ' + s.total + ' left' + suffix);
    }
  });
  lines.push('');
  if (totalLeft === 0) {
    lines.push('All sessions in this package have been completed. Thank you!');
  } else {
    lines.push('Package valid through: ' + expStr);
  }
  appendSignature_(lines, settings.studioName);

  var alertText;
  if (selectedSlots.length === 1) {
    var u0 = updatedByNum[selectedSlots[0].num];
    alertText = 'Logged ' + u0.name + ' #' + u0.used + '/' + u0.total + ' (' + refs[0] + ')';
  } else {
    var names = selectedSlots.map(function (s) { return s.name; }).join(' + ');
    alertText = 'Logged ' + names + ' (' + refs.join(', ') + ')';
  }

  return {
    ok: 'yes',
    send_sms: 'yes',
    phone: pkg.phone,
    message: lines.join('\n'),
    ref: refs.join(', '),
    alert: alertText
  };
}

function sendWelcome_(pkgId, now) {
  var settings = getSettings_();
  var pkg = findPackageById_(pkgId, now);
  if (!pkg) {
    return { ok: 'no', send_sms: 'no', alert: 'Package not found: ' + pkgId };
  }
  if (!pkg.phone) {
    return { ok: 'no', send_sms: 'no', alert: 'No phone number set for ' + pkg.client + '.' };
  }

  var startStr = formatHumanDate_(pkg.startDate, settings.tz);
  var expStr = formatHumanDate_(pkg.expDate, settings.tz);
  var ref = nextLogRef_();

  var logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
  logSheet.appendRow([
    ref,
    pkg.id,
    now,
    pkg.client,
    0,
    'Welcome & Terms SMS',
    '-',
    formatSnapshot_(pkg.slots),
    expStr,
    'SENT',
    pkg.phone,
    'Package confirmation sent'
  ]);
  SpreadsheetApp.flush();

  var lines = [
    'Hi ' + pkg.client + '! Welcome to your Massage Package.',
    '',
    'Included in your package:'
  ];
  pkg.slots.forEach(function (s) {
    if (s.total > 0) {
      lines.push('• ' + s.name + ': ' + s.total + ' sessions');
    }
  });
  lines.push('');
  lines.push('Start date: ' + startStr);
  lines.push('Valid through: ' + expStr + ' (' + settings.durationMonths + ' months)');
  lines.push('');
  lines.push('After each visit, you will receive a quick text receipt with your updated balance.');
  appendSignature_(lines, settings.studioName);

  return {
    ok: 'yes',
    send_sms: 'yes',
    phone: pkg.phone,
    message: lines.join('\n'),
    ref: ref,
    alert: 'Welcome & 6-month terms ready for ' + pkg.client
  };
}

function sendBalance_(pkgId, now) {
  var settings = getSettings_();
  var pkg = findPackageById_(pkgId, now);
  if (!pkg) {
    return { ok: 'no', send_sms: 'no', alert: 'Package not found: ' + pkgId };
  }
  if (!pkg.phone) {
    return { ok: 'no', send_sms: 'no', alert: 'No phone number set for ' + pkg.client + '.' };
  }

  var expStr = formatHumanDate_(pkg.expDate, settings.tz);
  var totalLeft = sumLeft_(pkg.slots);
  var lines = [
    'Hi ' + pkg.client + '! Here is your current massage package balance:',
    ''
  ];
  pkg.slots.forEach(function (s) {
    if (s.total > 0) {
      var suffix = s.left === 0 ? ' (completed)' : '';
      lines.push('• ' + s.name + ': ' + s.left + ' of ' + s.total + ' left' + suffix);
    }
  });
  lines.push('');
  if (totalLeft === 0) {
    lines.push('All sessions in this package have been completed.');
  } else if (pkg.isExpired) {
    lines.push('Package expired on: ' + expStr);
  } else {
    lines.push('Package valid through: ' + expStr);
  }
  appendSignature_(lines, settings.studioName);

  return {
    ok: 'yes',
    send_sms: 'yes',
    phone: pkg.phone,
    message: lines.join('\n'),
    alert: 'Balance summary ready for ' + pkg.client
  };
}

function undoLastSession_(pkgId, now) {
  var settings = getSettings_();
  var pkg = findPackageById_(pkgId, now);
  if (!pkg) {
    return { ok: 'no', send_sms: 'no', alert: 'Package not found: ' + pkgId };
  }

  var logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
  var lastRow = logSheet.getLastRow();
  if (lastRow < 2) {
    return { ok: 'no', send_sms: 'no', alert: 'No visits found to undo.' };
  }

  var data = logSheet.getRange(2, 1, lastRow - 1, 12).getValues();
  var targetIdx = -1;
  for (var i = data.length - 1; i >= 0; i--) {
    var rowPkg = String(data[i][L_COL.PKG_ID - 1]).trim();
    var rowStatus = String(data[i][L_COL.STATUS - 1]).trim().toUpperCase();
    var rowSlot = Number(data[i][L_COL.SLOT_NUM - 1]);
    if (rowPkg === pkg.id && rowStatus === 'ACTIVE' && rowSlot >= 1 && rowSlot <= 3) {
      targetIdx = i;
      break;
    }
  }

  if (targetIdx === -1) {
    return { ok: 'no', send_sms: 'no', alert: 'No active visit found for ' + pkg.client + ' to undo.' };
  }

  // If this visit was logged as part of a multi-service combo, undo all active rows in that combo together
  var comboTag = extractComboTag_(data[targetIdx][L_COL.NOTES - 1]);
  var indicesToVoid = [];
  if (comboTag) {
    for (var j = 0; j < data.length; j++) {
      var rPkg = String(data[j][L_COL.PKG_ID - 1]).trim();
      var rStatus = String(data[j][L_COL.STATUS - 1]).trim().toUpperCase();
      var rSlot = Number(data[j][L_COL.SLOT_NUM - 1]);
      if (rPkg === pkg.id && rStatus === 'ACTIVE' && rSlot >= 1 && rSlot <= 3 &&
          extractComboTag_(data[j][L_COL.NOTES - 1]) === comboTag) {
        indicesToVoid.push(j);
      }
    }
  } else {
    indicesToVoid.push(targetIdx);
  }

  var voidStamp = Utilities.formatDate(now, settings.tz, 'yyyy-MM-dd HH:mm');
  var voidedRefs = [];
  var voidedServices = [];
  var decrements = { 1: 0, 2: 0, 3: 0 };

  indicesToVoid.forEach(function (idx) {
    var sheetRow = idx + 2;
    var ref = String(data[idx][L_COL.REF - 1]);
    var slotNum = Number(data[idx][L_COL.SLOT_NUM - 1]);
    var service = String(data[idx][L_COL.EVENT - 1]);
    var oldNotes = String(data[idx][L_COL.NOTES - 1] || '');
    var newNotes = (oldNotes ? oldNotes + ' | ' : '') + 'Voided on ' + voidStamp;

    logSheet.getRange(sheetRow, L_COL.STATUS).setValue('VOID');
    logSheet.getRange(sheetRow, L_COL.NOTES).setValue(newNotes);

    voidedRefs.push(ref);
    voidedServices.push(service);
    decrements[slotNum] = (decrements[slotNum] || 0) + 1;
  });
  SpreadsheetApp.flush();

  var updatedSlots = pkg.slots.map(function (s) {
    var dec = decrements[s.num] || 0;
    if (dec > 0) {
      var u = Math.max(0, s.used - dec);
      return { num: s.num, name: s.name, total: s.total, used: u, left: s.total - u };
    }
    return s;
  });

  var expStr = formatHumanDate_(pkg.expDate, settings.tz);
  var introLine;
  if (voidedRefs.length === 1) {
    introLine = 'Hi ' + pkg.client + '! Quick correction: entry ' + voidedRefs[0] +
      ' (' + voidedServices[0] + ') was logged by mistake and has been removed.';
  } else {
    introLine = 'Hi ' + pkg.client + '! Quick correction: entries ' + voidedRefs.join(', ') +
      ' (' + voidedServices.join(' + ') + ') were logged by mistake and have been removed.';
  }

  var lines = [
    introLine,
    '',
    'Updated remaining balance:'
  ];
  updatedSlots.forEach(function (s) {
    if (s.total > 0) {
      lines.push('• ' + s.name + ': ' + s.left + ' of ' + s.total + ' left');
    }
  });
  lines.push('');
  lines.push('Package valid through: ' + expStr);
  appendSignature_(lines, settings.studioName);

  return {
    ok: 'yes',
    send_sms: 'yes',
    phone: pkg.phone,
    message: lines.join('\n'),
    alert: 'Undid ' + voidedRefs.join(', ') + ' (' + voidedServices.join(' + ') + '). Correction SMS ready.'
  };
}

function sendDueReminderForPackage_(pkgId, now) {
  var res = processReminders_(now, false, pkgId);
  if (!res.reminders.length) {
    return { ok: 'no', send_sms: 'no', alert: 'No reminder is currently due for ' + pkgId + '.' };
  }
  var rem = res.reminders[0];
  return {
    ok: 'yes',
    send_sms: 'yes',
    phone: rem.phone,
    message: rem.message,
    alert: 'Reminder marked sent and SMS ready for ' + rem.client
  };
}

// ============================================================================
// AUTOMATIC 2-MONTH & 1-MONTH EXPIRATION REMINDERS
// ============================================================================

function processReminders_(now, dryRun, onlyPkgId) {
  var settings = getSettings_();
  var packages = getPackages_(now);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pkgSheet = ss.getSheetByName(SHEET_PACKAGES);
  var logSheet = ss.getSheetByName(SHEET_LOG);

  var todayKey = dateKey_(now, settings.tz);
  var dueList = [];

  packages.forEach(function (pkg) {
    if (onlyPkgId && pkg.id !== onlyPkgId) return;
    if (pkg.status !== 'Active' || !pkg.phone || !pkg.expDate) return;
    if (sumLeft_(pkg.slots) <= 0) return;

    var expKey = dateKey_(pkg.expDate, settings.tz);
    if (todayKey > expKey) return; // already expired

    var firstRemKey = addMonthsToKey_(expKey, -settings.firstRemMonths);
    var secondRemKey = addMonthsToKey_(expKey, -settings.secondRemMonths);
    var expStr = formatHumanDate_(pkg.expDate, settings.tz);

    var sendType = null;
    if (todayKey >= secondRemKey && !pkg.rem1Sent) {
      sendType = '1_MONTH';
    } else if (todayKey >= firstRemKey && todayKey < secondRemKey && !pkg.rem2Sent) {
      sendType = '2_MONTHS';
    }

    if (!sendType) return;

    var msgLines;
    var eventLabel;
    if (sendType === '2_MONTHS') {
      eventLabel = settings.firstRemMonths + '-Month Reminder';
      var m1Word = settings.firstRemMonths === 1 ? '1 more month' : (settings.firstRemMonths + ' more months');
      msgLines = [
        'Hi ' + pkg.client + '! Friendly reminder that your massage package is valid for ' +
          m1Word + ' (through ' + expStr + ').',
        '',
        'Remaining balance:'
      ];
    } else {
      eventLabel = settings.secondRemMonths + '-Month Reminder';
      var m2Phrase = settings.secondRemMonths === 1
        ? '1 month remains'
        : (settings.secondRemMonths + ' months remain');
      msgLines = [
        'Hi ' + pkg.client + '! Friendly reminder that ' +
          m2Phrase + ' on your massage package (valid through ' + expStr + ').',
        '',
        'Remaining balance:'
      ];
    }

    pkg.slots.forEach(function (s) {
      if (s.total > 0 && s.left > 0) {
        msgLines.push('• ' + s.name + ': ' + s.left + ' of ' + s.total + ' left');
      }
    });
    msgLines.push('');
    if (sendType === '2_MONTHS') {
      msgLines.push('Let me know whenever you would like to schedule your next sessions!');
    } else {
      msgLines.push('Please reach out soon so we can reserve convenient times before your package expires!');
    }
    appendSignature_(msgLines, settings.studioName);

    var fullMessage = msgLines.join('\n');
    dueList.push({
      package_id: pkg.id,
      client: pkg.client,
      type: sendType,
      label: eventLabel,
      phone: pkg.phone,
      message: fullMessage
    });

    if (!dryRun) {
      if (sendType === '2_MONTHS') {
        pkgSheet.getRange(pkg.row, P_COL.REM_2M).setValue(todayKey);
      } else {
        pkgSheet.getRange(pkg.row, P_COL.REM_1M).setValue(todayKey);
        if (!pkg.rem2Sent) {
          pkgSheet.getRange(pkg.row, P_COL.REM_2M).setValue('Skipped');
        }
      }

      var ref = nextLogRef_();
      logSheet.appendRow([
        ref,
        pkg.id,
        now,
        pkg.client,
        0,
        eventLabel,
        '-',
        formatSnapshot_(pkg.slots),
        expStr,
        'SENT',
        pkg.phone,
        'Expiration reminder'
      ]);

      if (settings.emailCopy) {
        try {
          MailApp.sendEmail(
            settings.emailCopy,
            'Package Reminder Triggered: ' + pkg.client + ' (' + eventLabel + ')',
            'Reminder SMS prepared for ' + pkg.client + ' (' + pkg.phone + '):\n\n' + fullMessage
          );
        } catch (mailErr) {
          // Do not block SMS dispatch if email fails
        }
      }
    }
  });

  if (!dryRun && dueList.length) {
    SpreadsheetApp.flush();
  }

  return {
    ok: 'yes',
    count: dueList.length,
    reminders: dueList
  };
}

// ============================================================================
// MOBILE WEB PANEL (MULTI-SELECT & QUICK COMBOS FOR IPHONE)
// ============================================================================

function renderMobileApp_(initialToken) {
  var safeToken = JSON.stringify(initialToken || '');
  var html = [
    '<!DOCTYPE html>',
    '<html><head><meta charset="utf-8">',
    '<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">',
    '<meta name="apple-mobile-web-app-capable" content="yes">',
    '<meta name="apple-mobile-web-app-title" content="Massage Log">',
    '<title>Massage Package Tracker</title>',
    '<style>',
    '*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}',
    'body{margin:0;padding:16px;font-family:-apple-system,BlinkMacSystemFont,"SF Pro Text",Segoe UI,Roboto,sans-serif;background:#f4f6f8;color:#1b2430;max-width:520px;margin:0 auto}',
    'h1{font-size:21px;margin:4px 0 14px;font-weight:700;letter-spacing:-0.3px}',
    '.card{background:#fff;border-radius:16px;padding:16px;margin-bottom:14px;box-shadow:0 2px 10px rgba(15,23,42,0.06)}',
    '.pkg-head{display:flex;justify-content:space-between;align-items:flex-start;gap:8px;margin-bottom:10px}',
    '.pkg-name{font-size:20px;font-weight:700}',
    '.pkg-id{font-size:12px;color:#64748b;margin-top:2px}',
    '.badge{font-size:12px;font-weight:600;padding:5px 10px;border-radius:999px;background:#e8f5e9;color:#1b5e20;white-space:nowrap}',
    '.badge.exp{background:#ffebee;color:#b71c1c}',
    '.hint{font-size:12px;color:#64748b;margin:0 0 8px}',
    '.slot{border:1.5px solid #e2e8f0;border-radius:13px;padding:12px 13px;margin-bottom:9px;display:flex;justify-content:space-between;align-items:center;gap:12px;cursor:pointer;transition:background .12s,border-color .12s;user-select:none}',
    '.slot.selected{border-color:#0f766e;background:#f0fdfa}',
    '.slot.disabled{opacity:.5;cursor:not-allowed;background:#f8fafc}',
    '.slot-title{font-weight:600;font-size:15px}',
    '.slot-meta{font-size:13px;color:#475569;margin-top:3px}',
    '.bar{height:5px;background:#e2e8f0;border-radius:999px;overflow:hidden;margin-top:6px;width:150px;max-width:100%}',
    '.bar-fill{height:100%;background:#0f766e;border-radius:999px}',
    '.check{width:28px;height:28px;border-radius:999px;border:2px solid #cbd5e1;display:flex;align-items:center;justify-content:center;font-size:16px;font-weight:700;color:transparent;flex-shrink:0;background:#fff}',
    '.slot.selected .check{border-color:#0f766e;background:#0f766e;color:#fff}',
    '.slot.disabled .check{border-color:#e2e8f0;background:#f1f5f9}',
    '.combo-bar{display:flex;flex-wrap:wrap;gap:6px;margin:2px 0 12px;align-items:center}',
    '.combo-label{font-size:12px;color:#64748b;margin-right:2px}',
    '.pill{border:1px solid #cbd5e1;background:#f8fafc;color:#1e293b;border-radius:999px;padding:6px 11px;font-size:12px;font-weight:600;cursor:pointer}',
    '.pill.active{border-color:#0f766e;background:#ccfbf1;color:#115e59}',
    'button,.btn-link{border:0;border-radius:12px;font-size:14px;font-weight:600;padding:11px 14px;cursor:pointer;text-decoration:none;display:inline-flex;align-items:center;justify-content:center}',
    '.btn-primary{background:#0f766e;color:#fff;width:100%;padding:13px 16px;font-size:15px}',
    '.btn-primary:disabled{background:#cbd5e1;color:#64748b;cursor:not-allowed}',
    '.btn-row{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}',
    '.btn-sec{background:#eef2f6;color:#1e293b;flex:1;min-width:105px;font-size:13px;padding:10px}',
    '.btn-warn{background:#fff3cd;color:#854d0e;width:100%;margin-bottom:10px}',
    '.btn-danger{background:#fee2e2;color:#991b1b;flex:1;min-width:105px;font-size:13px;padding:10px}',
    '.sms-box{background:#ecfdf5;border:1px solid #a7f3d0;border-radius:14px;padding:14px;margin-bottom:14px}',
    '.sms-pre{white-space:pre-wrap;font-size:13px;background:#fff;border-radius:10px;padding:10px;border:1px solid #d1fae5;margin:10px 0;line-height:1.4}',
    '.btn-sms{background:#007aff;color:#fff;width:100%;padding:13px;font-size:16px;margin-bottom:8px}',
    '.alert{background:#fef2f2;border:1px solid #fecaca;color:#991b1b;padding:12px;border-radius:12px;margin-bottom:12px;font-size:14px}',
    '.log-item{font-size:13px;padding:8px 0;border-bottom:1px solid #f1f5f9;display:flex;justify-content:space-between;gap:8px}',
    '.log-item:last-child{border-bottom:0}',
    '.void{text-decoration:line-through;color:#94a3b8}',
    '.muted{color:#64748b;font-size:12px}',
    'input{width:100%;padding:12px;border:1px solid #cbd5e1;border-radius:10px;font-size:15px;margin:8px 0 12px}',
    '</style></head><body>',
    '<h1 id="title">Massage Package Tracker</h1>',
    '<div id="alertArea"></div>',
    '<div id="smsArea"></div>',
    '<div id="mainArea"><div class="card">Loading packages...</div></div>',
    '<script>',
    'var TOKEN = ' + safeToken + ';',
    'var STATE = null;',
    'var SELECTED = {};',
    'var BUSY = false;',
    'function esc(s){return String(s||"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/\'/g,"&#39;");}',
    'function shortName(name){',
    '  var n=String(name||"").trim();',
    '  if(/^her\\s/i.test(n)) return "Her";',
    '  if(/^his\\s/i.test(n)) return "His";',
    '  return n.replace(/\\s+massage$/i,"") || n;',
    '}',
    'function getPkgCombos(p){',
    '  if(p.isExpired) return [];',
    '  var av=[];',
    '  for(var i=0;i<p.slots.length;i++){if(p.slots[i].left>0)av.push(p.slots[i]);}',
    '  if(av.length<2) return [];',
    '  var out=[];',
    '  for(var a=0;a<av.length;a++){',
    '    for(var b=a+1;b<av.length;b++){',
    '      out.push({label:shortName(av[a].name)+" + "+shortName(av[b].name),nums:[av[a].num,av[b].num]});',
    '    }',
    '  }',
    '  if(av.length===3){',
    '    out.push({label:"All 3",nums:[av[0].num,av[1].num,av[2].num]});',
    '  }',
    '  return out;',
    '}',
    'function getSelNums(pkgId){',
    '  var map=SELECTED[pkgId]||{};',
    '  var out=[];',
    '  [1,2,3].forEach(function(n){if(map[n])out.push(n);});',
    '  return out;',
    '}',
    'function sameNums(a,b){',
    '  if(a.length!==b.length) return false;',
    '  for(var i=0;i<a.length;i++){if(a[i]!==b[i])return false;}',
    '  return true;',
    '}',
    'function showAlert(msg){document.getElementById("alertArea").innerHTML=msg?("<div class=\\"alert\\">"+esc(msg)+"</div>"):"";}',
    'function showSms(res){',
    '  if(!res||res.send_sms!=="yes"){document.getElementById("smsArea").innerHTML="";return;}',
    '  var smsUrl="sms:"+encodeURIComponent(res.phone)+"?&body="+encodeURIComponent(res.message);',
    '  var box=document.createElement("div");box.className="sms-box";',
    '  box.innerHTML="<div style=\\"font-weight:700;color:#065f46\\">"+esc(res.alert||"SMS Ready")+"</div>"+',
    '    "<div class=\\"sms-pre\\">"+esc(res.message)+"</div>"+',
    '    "<a class=\\"btn-link btn-sms\\" target=\\"_top\\" href=\\""+smsUrl+"\\">Open in Messages (Send SMS)</a>"+',
    '    "<button class=\\"btn-sec\\" style=\\"width:100%\\" id=\\"copyBtn\\">Copy SMS Text</button>";',
    '  var area=document.getElementById("smsArea");area.innerHTML="";area.appendChild(box);',
    '  document.getElementById("copyBtn").onclick=function(){if(navigator.clipboard){navigator.clipboard.writeText(res.message);this.textContent="Copied!";}};',
    '  window.scrollTo({top:0,behavior:"smooth"});',
    '}',
    'function runCmd(cmd,confirmText,clickedBtn){',
    '  if(BUSY) return;',
    '  if(confirmText && !confirm(confirmText)) return;',
    '  BUSY=true;',
    '  showAlert("");',
    '  if(clickedBtn){clickedBtn.textContent="Saving...";}',
    '  var btns=document.querySelectorAll("button");for(var i=0;i<btns.length;i++)btns[i].disabled=true;',
    '  google.script.run.withSuccessHandler(function(res){',
    '    BUSY=false;',
    '    if(res.ok==="yes"){SELECTED={};showSms(res);}else{showAlert(res.alert||"Action blocked.");}',
    '    loadState();',
    '  }).withFailureHandler(function(err){',
    '    BUSY=false;',
    '    showAlert("Error: "+(err&&err.message?err.message:err));loadState();',
    '  }).webExecute(TOKEN,cmd);',
    '}',
    'function renderPackages(){',
    '  if(!STATE) return;',
    '  document.getElementById("title").textContent=STATE.studioName;',
    '  var html="";',
    '  if(!STATE.packages.length){html="<div class=\\"card\\">No active packages found in the Packages tab.</div>";}',
    '  STATE.packages.forEach(function(p){',
    '    var selNums=getSelNums(p.id);',
    '    var selMap=SELECTED[p.id]||{};',
    '    html+="<div class=\\"card\\">";',
    '    html+="<div class=\\"pkg-head\\"><div><div class=\\"pkg-name\\">"+esc(p.client)+"</div><div class=\\"pkg-id\\">"+esc(p.id)+" • "+esc(p.phone)+"</div></div>";',
    '    html+="<div class=\\"badge"+(p.isExpired?" exp":"")+"\\">"+(p.isExpired?"Expired ":"Valid through ")+esc(p.expStr)+"</div></div>";',
    '    if(p.dueReminder){',
    '      html+="<button class=\\"btn-warn\\" data-cmd=\\"send_due_reminder|"+esc(p.id)+"|0\\" data-confirm=\\"Prepare "+esc(p.dueReminder.label)+" SMS for "+esc(p.client)+"?\\">Reminder Due: Send "+esc(p.dueReminder.label)+" SMS</button>";',
    '    }',
    '    if(!p.isExpired){html+="<div class=\\"hint\\">Tap 1 or more services (or a combo), then press Log:</div>";}',
    '    p.slots.forEach(function(s){',
    '      var pct=s.total>0?Math.round((s.left/s.total)*100):0;',
    '      var dis=(p.isExpired||s.left<=0);',
    '      var isSel=(!dis && !!selMap[s.num]);',
    '      var cls="slot"+(dis?" disabled":(isSel?" selected":""));',
    '      html+="<div role=\\"button\\" tabindex=\\"0\\" class=\\""+cls+"\\" data-toggle-pkg=\\""+esc(p.id)+"\\" data-toggle-slot=\\""+s.num+"\\">"+',
    '        "<div><div class=\\"slot-title\\">"+esc(s.name)+"</div>"+',
    '        "<div class=\\"slot-meta\\">"+s.left+" of "+s.total+" left ("+s.used+" used)</div>"+',
    '        "<div class=\\"bar\\"><div class=\\"bar-fill\\" style=\\"width:"+pct+"%\\"></div></div></div>"+',
    '        "<div class=\\"check\\">"+(isSel?"&#10003;":"")+"</div></div>";',
    '    });',
    '    var combos=getPkgCombos(p);',
    '    if(combos.length){',
    '      html+="<div class=\\"combo-bar\\"><span class=\\"combo-label\\">Combos:</span>";',
    '      combos.forEach(function(c){',
    '        var active=sameNums(selNums,c.nums)?" active":"";',
    '        html+="<button type=\\"button\\" class=\\"pill"+active+"\\" data-combo-pkg=\\""+esc(p.id)+"\\" data-combo-nums=\\""+c.nums.join(",")+"\\">"+esc(c.label)+"</button>";',
    '      });',
    '      html+="</div>";',
    '    }',
    '    var logBtnLabel="Select services above";',
    '    var logDisabled=" disabled";',
    '    var logCmd="";',
    '    if(!p.isExpired && selNums.length>0){',
    '      var selSlots=p.slots.filter(function(s){return !!selMap[s.num];});',
    '      if(selSlots.length===1){',
    '        logBtnLabel="Log & Send SMS ("+selSlots[0].name+")";',
    '      }else if(selSlots.length===3){',
    '        logBtnLabel="Log & Send SMS (All 3)";',
    '      }else{',
    '        var shortList=selSlots.map(function(s){return shortName(s.name);}).join(" + ");',
    '        logBtnLabel="Log & Send SMS ("+shortList+")";',
    '      }',
    '      logDisabled="";',
    '      logCmd="log|"+p.id+"|"+selNums.join(",");',
    '    }',
    '    html+="<button type=\\"button\\" class=\\"btn-primary\\""+logDisabled+(logCmd?(" data-cmd=\\""+esc(logCmd)+"\\""):"")+">"+esc(logBtnLabel)+"</button>";',
    '    html+="<div class=\\"btn-row\\">";',
    '    html+="<button type=\\"button\\" class=\\"btn-sec\\" data-cmd=\\"balance|"+esc(p.id)+"|0\\">Balance SMS</button>";',
    '    html+="<button type=\\"button\\" class=\\"btn-sec\\" data-cmd=\\"welcome|"+esc(p.id)+"|0\\" data-confirm=\\"Send 6-month Welcome & Terms SMS to "+esc(p.client)+"?\\">Welcome (6-Mo)</button>";',
    '    if(p.lastVisit){',
    '      html+="<button type=\\"button\\" class=\\"btn-danger\\" data-cmd=\\"undo|"+esc(p.id)+"|0\\" data-confirm=\\"Undo "+esc(p.lastVisit.label)+" ("+esc(p.lastVisit.service)+")?\\">Undo "+esc(p.lastVisit.label)+"</button>";',
    '    }',
    '    html+="</div></div>";',
    '  });',
    '  if(STATE.recentLogs&&STATE.recentLogs.length){',
    '    html+="<div class=\\"card\\"><div style=\\"font-weight:700;margin-bottom:8px\\">Recent Activity</div>";',
    '    STATE.recentLogs.forEach(function(l){',
    '      var cls=l.status==="VOID"?" void":"";',
    '      html+="<div class=\\"log-item"+cls+"\\"><div><strong>"+esc(l.ref)+"</strong> "+esc(l.event)+(l.session!=="-"?(" ("+esc(l.session)+")"):"")+"<div class=\\"muted\\">"+esc(l.client)+" • "+esc(l.when)+"</div></div><div class=\\"muted\\">"+esc(l.status)+"</div></div>";',
    '    });',
    '    html+="</div>";',
    '  }',
    '  document.getElementById("mainArea").innerHTML=html;',
    '}',
    'document.getElementById("mainArea").addEventListener("click",function(ev){',
    '  if(BUSY) return;',
    '  var comboBtn=ev.target.closest("button[data-combo-pkg]");',
    '  if(comboBtn){',
    '    var cPkg=comboBtn.getAttribute("data-combo-pkg");',
    '    var nums=comboBtn.getAttribute("data-combo-nums").split(",").map(function(x){return parseInt(x,10);});',
    '    if(sameNums(getSelNums(cPkg),nums)){',
    '      SELECTED[cPkg]={};',
    '    }else{',
    '      var next={};nums.forEach(function(n){next[n]=true;});SELECTED[cPkg]=next;',
    '    }',
    '    renderPackages();',
    '    return;',
    '  }',
    '  var slotEl=ev.target.closest("div[data-toggle-pkg]");',
    '  if(slotEl && !slotEl.classList.contains("disabled")){',
    '    var tPkg=slotEl.getAttribute("data-toggle-pkg");',
    '    var tSlot=parseInt(slotEl.getAttribute("data-toggle-slot"),10);',
    '    if(!SELECTED[tPkg]) SELECTED[tPkg]={};',
    '    SELECTED[tPkg][tSlot]=!SELECTED[tPkg][tSlot];',
    '    renderPackages();',
    '    return;',
    '  }',
    '  var btn=ev.target.closest("button[data-cmd]");',
    '  if(!btn||btn.disabled) return;',
    '  runCmd(btn.getAttribute("data-cmd"),btn.getAttribute("data-confirm")||"",btn);',
    '});',
    'function renderTokenPrompt(msg){',
    '  showAlert(msg||"");',
    '  document.getElementById("mainArea").innerHTML="<div class=\\"card\\"><div style=\\"font-weight:700\\">Enter Secret Token</div>"+',
    '    "<div class=\\"muted\\" style=\\"margin-top:4px\\">Find it in Settings -> Secret Token (cell B2)</div>"+',
    '    "<input id=\\"tokIn\\" placeholder=\\"Paste token here\\" value=\\""+esc(TOKEN)+"\\">"+',
    '    "<button class=\\"btn-primary\\" id=\\"tokBtn\\">Open Panel</button></div>";',
    '  document.getElementById("tokBtn").onclick=function(){TOKEN=document.getElementById("tokIn").value.trim();loadState();};',
    '}',
    'function loadState(){',
    '  if(!TOKEN){renderTokenPrompt("");return;}',
    '  google.script.run.withSuccessHandler(function(st){',
    '    if(!st||st.ok!=="yes"){renderTokenPrompt(st?st.alert:"Unauthorized");return;}',
    '    STATE=st;',
    '    renderPackages();',
    '  }).withFailureHandler(function(err){',
    '    showAlert("Connection error: "+(err&&err.message?err.message:err));',
    '  }).webGetState(TOKEN);',
    '}',
    'loadState();',
    '</script></body></html>'
  ].join('\n');

  return HtmlService.createHtmlOutput(html)
    .setTitle('Massage Package Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

// ============================================================================
// DATA ACCESS & HELPERS
// ============================================================================

function getSettings_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_SETTINGS);
  var defaults = {
    token: '',
    studioName: '',
    dupMinutes: 3,
    durationMonths: 6,
    firstRemMonths: 2,
    secondRemMonths: 1,
    emailCopy: '',
    webAppUrl: '',
    tz: ss.getSpreadsheetTimeZone() || 'America/Los_Angeles'
  };
  if (!sheet || sheet.getLastRow() < 2) return defaults;

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  var map = {};
  rows.forEach(function (r) {
    map[String(r[0]).trim()] = r[1];
  });

  defaults.token = String(map['Secret Token'] || '').trim();
  defaults.studioName = String(map['Therapist / Studio Name'] || '').trim();
  defaults.dupMinutes = Number(map['Duplicate Lock (minutes)']) || 3;
  defaults.durationMonths = Number(map['Package Duration (months)']) || 6;
  defaults.firstRemMonths = Number(map['First Reminder (months before)']) || 2;
  defaults.secondRemMonths = Number(map['Second Reminder (months before)']) || 1;
  defaults.emailCopy = String(map['Email Copy For Reminders'] || '').trim();
  defaults.webAppUrl = String(map['Web App URL'] || '').trim();
  if (map['Timezone']) {
    defaults.tz = String(map['Timezone']).trim();
  }
  return defaults;
}

function getPackages_(now) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pkgSheet = ss.getSheetByName(SHEET_PACKAGES);
  if (!pkgSheet || pkgSheet.getLastRow() < 2) return [];

  var settings = getSettings_();
  var usedMap = computeActiveUsageMap_();
  var rows = pkgSheet.getRange(2, 1, pkgSheet.getLastRow() - 1, 21).getValues();
  var todayKey = dateKey_(now, settings.tz);
  var result = [];

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var id = String(r[P_COL.ID - 1] || '').trim();
    if (!id) continue;

    var startDate = parseDateVal_(r[P_COL.START_DATE - 1]);
    var expDate = parseDateVal_(r[P_COL.EXP_DATE - 1]);
    if (!expDate && startDate) {
      var expKeyCalc = addMonthsToKey_(dateKey_(startDate, settings.tz), settings.durationMonths);
      expDate = parseDateVal_(expKeyCalc);
    }

    var isExpired = false;
    if (expDate) {
      isExpired = todayKey > dateKey_(expDate, settings.tz);
    }

    var slots = [];
    var slotDefs = [
      { num: 1, nameCol: P_COL.S1_NAME, totCol: P_COL.S1_TOTAL },
      { num: 2, nameCol: P_COL.S2_NAME, totCol: P_COL.S2_TOTAL },
      { num: 3, nameCol: P_COL.S3_NAME, totCol: P_COL.S3_TOTAL }
    ];
    slotDefs.forEach(function (sd) {
      var name = String(r[sd.nameCol - 1] || '').trim();
      var total = Math.max(0, Number(r[sd.totCol - 1]) || 0);
      var used = (usedMap[id] && usedMap[id][sd.num]) ? usedMap[id][sd.num] : 0;
      var left = Math.max(0, total - used);
      slots.push({ num: sd.num, name: name || ('Service ' + sd.num), total: total, used: used, left: left });
    });

    result.push({
      row: i + 2,
      id: id,
      client: String(r[P_COL.CLIENT - 1] || '').trim(),
      phone: normalizePhone_(r[P_COL.PHONE - 1]),
      startDate: startDate,
      expDate: expDate,
      isExpired: isExpired,
      slots: slots,
      status: String(r[P_COL.STATUS - 1] || 'Active').trim(),
      rem2Sent: String(r[P_COL.REM_2M - 1] || '').trim(),
      rem1Sent: String(r[P_COL.REM_1M - 1] || '').trim()
    });
  }
  return result;
}

function findPackageById_(pkgId, now) {
  var all = getPackages_(now);
  for (var i = 0; i < all.length; i++) {
    if (all[i].id === pkgId) return all[i];
  }
  return null;
}

function computeActiveUsageMap_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  var map = {};
  if (!logSheet || logSheet.getLastRow() < 2) return map;

  var rows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 10).getValues();
  rows.forEach(function (r) {
    var status = String(r[L_COL.STATUS - 1] || '').trim().toUpperCase();
    if (status !== 'ACTIVE') return;
    var pkgId = String(r[L_COL.PKG_ID - 1] || '').trim();
    var slotNum = Number(r[L_COL.SLOT_NUM - 1]);
    if (!pkgId || slotNum < 1 || slotNum > 3) return;
    if (!map[pkgId]) map[pkgId] = { 1: 0, 2: 0, 3: 0 };
    map[pkgId][slotNum] += 1;
  });
  return map;
}

function getLastActiveVisitMap_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  var map = {};
  if (!logSheet || logSheet.getLastRow() < 2) return map;

  var rows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 12).getValues();
  var activeByPkg = {};
  rows.forEach(function (r) {
    var status = String(r[L_COL.STATUS - 1] || '').trim().toUpperCase();
    var slotNum = Number(r[L_COL.SLOT_NUM - 1]);
    if (status !== 'ACTIVE' || slotNum < 1 || slotNum > 3) return;
    var pkgId = String(r[L_COL.PKG_ID - 1] || '').trim();
    if (!pkgId) return;
    if (!activeByPkg[pkgId]) activeByPkg[pkgId] = [];
    activeByPkg[pkgId].push({
      ref: String(r[L_COL.REF - 1]),
      service: String(r[L_COL.EVENT - 1]),
      comboTag: extractComboTag_(r[L_COL.NOTES - 1])
    });
  });

  for (var pkgId in activeByPkg) {
    var list = activeByPkg[pkgId];
    var last = list[list.length - 1];
    var group = last.comboTag
      ? list.filter(function (x) { return x.comboTag === last.comboTag; })
      : [last];
    var refs = group.map(function (x) { return x.ref; });
    var services = group.map(function (x) { return x.service; });
    map[pkgId] = {
      ref: refs.join(', '),
      label: refs.join('+'),
      service: services.join(' + '),
      count: group.length
    };
  }
  return map;
}

function getRecentLogs_(limit, tz) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  if (!logSheet || logSheet.getLastRow() < 2) return [];
  var total = logSheet.getLastRow() - 1;
  var count = Math.min(limit, total);
  var startRow = logSheet.getLastRow() - count + 1;
  var rows = logSheet.getRange(startRow, 1, count, 10).getValues();
  var out = [];
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    var ts = parseDateVal_(r[L_COL.TIMESTAMP - 1]);
    out.push({
      ref: String(r[L_COL.REF - 1] || ''),
      client: String(r[L_COL.CLIENT - 1] || ''),
      event: String(r[L_COL.EVENT - 1] || ''),
      session: String(r[L_COL.SESSION_NUM - 1] || '-'),
      status: String(r[L_COL.STATUS - 1] || ''),
      when: ts ? Utilities.formatDate(ts, tz, 'MMM d, h:mm a') : ''
    });
  }
  return out;
}

function findRecentDuplicate_(pkgId, slotNum, now, dupMinutes) {
  if (!dupMinutes || dupMinutes <= 0) return null;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  if (!logSheet || logSheet.getLastRow() < 2) return null;

  var rows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 10).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    var status = String(r[L_COL.STATUS - 1] || '').trim().toUpperCase();
    if (status !== 'ACTIVE') continue;
    if (String(r[L_COL.PKG_ID - 1]).trim() !== pkgId) continue;
    if (Number(r[L_COL.SLOT_NUM - 1]) !== slotNum) continue;

    var ts = parseDateVal_(r[L_COL.TIMESTAMP - 1]);
    if (!ts) continue;
    var diffMin = (now.getTime() - ts.getTime()) / 60000;
    if (diffMin >= 0 && diffMin < dupMinutes) {
      return {
        ref: String(r[L_COL.REF - 1]),
        minutesAgo: Math.max(1, Math.round(diffMin))
      };
    }
    break;
  }
  return null;
}

function parseSlotNums_(raw) {
  var parts = String(raw || '').split(',');
  var seen = {};
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var n = parseInt(parts[i], 10);
    if (n >= 1 && n <= 3 && !seen[n]) {
      seen[n] = true;
      out.push(n);
    }
  }
  out.sort(function (a, b) { return a - b; });
  return out;
}

function shortSlotLabel_(name) {
  var n = String(name || '').trim();
  if (/^her\s/i.test(n)) return 'Her';
  if (/^his\s/i.test(n)) return 'His';
  return n.replace(/\s+massage$/i, '') || n;
}

function buildSlotCombos_(availSlots) {
  var out = [];
  for (var a = 0; a < availSlots.length; a++) {
    for (var b = a + 1; b < availSlots.length; b++) {
      out.push({
        label: shortSlotLabel_(availSlots[a].name) + ' + ' + shortSlotLabel_(availSlots[b].name),
        nums: [availSlots[a].num, availSlots[b].num]
      });
    }
  }
  if (availSlots.length === 3) {
    out.push({
      label: 'All 3 (' + availSlots.map(function (s) { return shortSlotLabel_(s.name); }).join(' + ') + ')',
      nums: [availSlots[0].num, availSlots[1].num, availSlots[2].num]
    });
  }
  return out;
}

function extractComboTag_(notes) {
  var m = String(notes || '').match(/Combo:\s*([#\d+]+)/);
  return m ? m[1] : '';
}

function nextLogRefNum_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  var lastRow = logSheet.getLastRow();
  var maxNum = Math.max(0, lastRow - 1);
  if (lastRow >= 2) {
    var refs = logSheet.getRange(2, L_COL.REF, lastRow - 1, 1).getValues();
    for (var i = 0; i < refs.length; i++) {
      var m = String(refs[i][0] || '').match(/(\d+)/);
      if (m) {
        var n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    }
  }
  return maxNum + 1;
}

function formatRefNum_(num) {
  var s = String(num);
  while (s.length < 3) s = '0' + s;
  return '#' + s;
}

function nextLogRef_() {
  return formatRefNum_(nextLogRefNum_());
}

function formatSnapshot_(slots) {
  return slots
    .filter(function (s) { return s.total > 0; })
    .map(function (s) { return s.name + ': ' + s.left + '/' + s.total; })
    .join(' | ');
}

function sumLeft_(slots) {
  return slots.reduce(function (acc, s) { return acc + (s.total > 0 ? s.left : 0); }, 0);
}

function appendSignature_(lines, studioName) {
  if (studioName) {
    lines.push('');
    lines.push('Warmly,');
    lines.push(studioName);
  }
}

function normalizePhone_(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  if (s.charAt(0) === '+') {
    return '+' + s.replace(/[^\d]/g, '');
  }
  var digits = s.replace(/[^\d]/g, '');
  if (digits.length === 10) return '+1' + digits;
  if (digits.length === 11 && digits.charAt(0) === '1') return '+' + digits;
  return s;
}

function parseDateVal_(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? null : val;
  }
  var str = String(val).trim();
  if (!str) return null;
  var m = str.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) {
    return new Date(
      parseInt(m[1], 10),
      parseInt(m[2], 10) - 1,
      parseInt(m[3], 10),
      m[4] ? parseInt(m[4], 10) : 12,
      m[5] ? parseInt(m[5], 10) : 0,
      m[6] ? parseInt(m[6], 10) : 0
    );
  }
  var d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

// Timezone-safe calendar YYYY-MM-DD key
function dateKey_(date, tz) {
  return Utilities.formatDate(date, tz, 'yyyy-MM-dd');
}

// Pure calendar month arithmetic on YYYY-MM-DD keys (immune to DST and timezone drift)
function addMonthsToKey_(ymd, months) {
  var parts = ymd.split('-');
  var year = parseInt(parts[0], 10);
  var monthIdx = parseInt(parts[1], 10) - 1 + months;
  var day = parseInt(parts[2], 10);

  var targetYear = year + Math.floor(monthIdx / 12);
  var targetMonthIdx = ((monthIdx % 12) + 12) % 12;
  var daysInMonth = new Date(Date.UTC(targetYear, targetMonthIdx + 1, 0)).getUTCDate();
  var clampedDay = Math.min(day, daysInMonth);

  var mm = String(targetMonthIdx + 1);
  if (mm.length < 2) mm = '0' + mm;
  var dd = String(clampedDay);
  if (dd.length < 2) dd = '0' + dd;
  return targetYear + '-' + mm + '-' + dd;
}

function formatHumanDate_(date, tz) {
  if (!date) return 'N/A';
  return Utilities.formatDate(date, tz, 'MMM d, yyyy');
}

function generateToken_(length) {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  var out = '';
  for (var i = 0; i < length; i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out;
}

function styleHeader_(sheet, numCols) {
  sheet.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground('#263238')
    .setFontColor('#ffffff');
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
