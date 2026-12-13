/**
 * Massage Package Tracker & SMS Automation (Google Sheets + Apple Shortcuts)
 *
 * Features:
 * - Supports couple & individual packages with up to 3 tracked service slots
 *   (default example: Her Body 8, His Body 8, Facial 4).
 * - Strict audit log (append-only Visit Log with Ref # numbers & VOID support).
 * - Automatic 6-month expiration date from package start date (timezone-safe).
 * - Automatic 2-month and 1-month reminder dispatch via daily iPhone Automation.
 * - Duplicate tap protection (default 3 minutes per package + slot).
 * - Works cleanly with Apple Shortcuts (ordered menu items + deterministic map).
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
    .addItem('2. Show Shortcut Token', 'showTokenDialog')
    .addItem('3. Preview Due Reminders (Dry Run)', 'previewRemindersDialog')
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
      ['Secret Token', token, 'Paste this exact token into your Apple Shortcuts'],
      ['Therapist / Studio Name', '', 'Optional signature added at the end of SMS (e.g. Elena)'],
      ['Duplicate Lock (minutes)', 3, 'Blocks accidental double-tap on the same service within X minutes'],
      ['Package Duration (months)', 6, 'Default validity period from Start Date'],
      ['First Reminder (months before)', 2, 'Send first expiration reminder this many months before expiry'],
      ['Second Reminder (months before)', 1, 'Send second expiration reminder this many months before expiry'],
      ['Email Copy For Reminders', '', 'Optional: therapist email to also receive a copy when reminders trigger'],
      ['Timezone', tz, 'Timezone used for SMS dates and logs']
    ];
    settingsSheet.getRange(1, 1, settingsData.length, 3).setValues(settingsData);
    styleHeader_(settingsSheet, 3);
    settingsSheet.setColumnWidth(1, 240);
    settingsSheet.setColumnWidth(2, 260);
    settingsSheet.setColumnWidth(3, 420);
    settingsSheet.setFrozenRows(1);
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

    // Add starter example row for the couple's package (8 Her Body + 8 His Body + 4 Facial)
    var todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    pkgSheet.getRange(2, 1, 1, pkgHeaders.length).setValues([[
      'PKG-001',
      'Client Name',
      '+15550000000',
      todayStr,
      '=IF(D2="","",EDATE(D2,VLOOKUP("Package Duration (months)",Settings!$A:$B,2,FALSE)))',
      'Her Body Massage', 8,
      '=IF(A2="","",COUNTIFS(\'Visit Log\'!$B:$B,A2,\'Visit Log\'!$E:$E,1,\'Visit Log\'!$J:$J,"ACTIVE"))',
      '=IF(A2="","",MAX(0,G2-H2))',
      'His Body Massage', 8,
      '=IF(A2="","",COUNTIFS(\'Visit Log\'!$B:$B,A2,\'Visit Log\'!$E:$E,2,\'Visit Log\'!$J:$J,"ACTIVE"))',
      '=IF(A2="","",MAX(0,K2-L2))',
      'Facial Massage', 4,
      '=IF(A2="","",COUNTIFS(\'Visit Log\'!$B:$B,A2,\'Visit Log\'!$E:$E,3,\'Visit Log\'!$J:$J,"ACTIVE"))',
      '=IF(A2="","",MAX(0,O2-P2))',
      'Active',
      '',
      '',
      'Replace Client Name and Phone before going live'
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

    // Status dropdown validation
    var statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Active', 'Paused', 'Completed', 'Expired'], true)
      .build();
    pkgSheet.getRange(2, P_COL.STATUS, 50, 1).setDataValidation(statusRule);

    // Highlight remaining columns lightly for quick scanning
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
  ui.alert(
    'Apple Shortcut Secret Token',
    'Your Secret Token is:\n\n' + settings.token + '\n\nCopy this value into your Apple Shortcuts.',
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

// ============================================================================
// WEB APP ENTRYPOINTS (APPLE SHORTCUTS)
// ============================================================================

function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  return jsonResponse_(handleRequest_(params, new Date()));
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
    var slotNum = parts[2] ? parseInt(parts[2], 10) : 0;

    return withLock_(function () {
      if (op === 'log') {
        return logSession_(pkgId, slotNum, now);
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

    var balLabel = prefix + 'Send Balance Summary';
    items.push(balLabel);
    map[balLabel] = 'balance|' + pkg.id + '|0';

    var welLabel = prefix + 'Send Welcome & 6-Mo Terms';
    items.push(welLabel);
    map[welLabel] = 'welcome|' + pkg.id + '|0';

    var lastVisit = lastActiveByPkg[pkg.id];
    if (lastVisit) {
      var undoLabel = prefix + 'Undo Last (' + lastVisit.ref + ': ' + lastVisit.service + ')';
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

function logSession_(pkgId, slotNum, now) {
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

  var slot = pkg.slots.filter(function (s) { return s.num === slotNum; })[0];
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

  // Duplicate tap guard (same package + same slot within X minutes)
  var dupCheck = findRecentDuplicate_(pkg.id, slot.num, now, settings.dupMinutes);
  if (dupCheck) {
    return {
      ok: 'no',
      send_sms: 'no',
      alert: 'Duplicate blocked: ' + slot.name + ' was already logged ' + dupCheck.minutesAgo +
        ' min ago (' + dupCheck.ref + '). Wait ' + settings.dupMinutes + ' min or check Visit Log.'
    };
  }

  // Compute updated counts deterministically
  var newUsed = slot.used + 1;
  var newLeft = slot.total - newUsed;
  var updatedSlots = pkg.slots.map(function (s) {
    if (s.num === slot.num) {
      return { num: s.num, name: s.name, total: s.total, used: newUsed, left: newLeft };
    }
    return s;
  });

  var ref = nextLogRef_();
  var sessionStr = newUsed + ' of ' + slot.total;
  var snapshot = formatSnapshot_(updatedSlots);
  var expStr = formatHumanDate_(pkg.expDate, settings.tz);

  var logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
  logSheet.appendRow([
    ref,
    pkg.id,
    now,
    pkg.client,
    slot.num,
    slot.name,
    sessionStr,
    snapshot,
    expStr,
    'ACTIVE',
    pkg.phone,
    ''
  ]);
  SpreadsheetApp.flush();

  var totalLeft = sumLeft_(updatedSlots);
  var visitDateStr = Utilities.formatDate(now, settings.tz, 'MMM d, yyyy') +
    ' at ' + Utilities.formatDate(now, settings.tz, 'h:mm a');

  var lines = [
    'Hi ' + pkg.client + '! Thank you for your visit today.',
    '',
    'Session recorded: ' + slot.name + ' (#' + newUsed + ' of ' + slot.total + ')',
    'Date: ' + visitDateStr,
    'Ref: ' + ref,
    '',
    'Remaining balance:'
  ];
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

  return {
    ok: 'yes',
    send_sms: 'yes',
    phone: pkg.phone,
    message: lines.join('\n'),
    ref: ref,
    alert: 'Logged ' + slot.name + ' #' + newUsed + '/' + slot.total + ' (' + ref + ')'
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
    alert: 'Welcome & 6-month terms prepared for ' + pkg.client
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
    alert: 'Balance summary prepared for ' + pkg.client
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

  var sheetRow = targetIdx + 2;
  var voidRef = String(data[targetIdx][L_COL.REF - 1]);
  var voidSlotNum = Number(data[targetIdx][L_COL.SLOT_NUM - 1]);
  var voidService = String(data[targetIdx][L_COL.EVENT - 1]);
  var oldNotes = String(data[targetIdx][L_COL.NOTES - 1] || '');
  var voidStamp = Utilities.formatDate(now, settings.tz, 'yyyy-MM-dd HH:mm');
  var newNotes = (oldNotes ? oldNotes + ' | ' : '') + 'Voided on ' + voidStamp;

  logSheet.getRange(sheetRow, L_COL.STATUS).setValue('VOID');
  logSheet.getRange(sheetRow, L_COL.NOTES).setValue(newNotes);
  SpreadsheetApp.flush();

  // Compute updated balance after voiding
  var updatedSlots = pkg.slots.map(function (s) {
    if (s.num === voidSlotNum) {
      var u = Math.max(0, s.used - 1);
      return { num: s.num, name: s.name, total: s.total, used: u, left: s.total - u };
    }
    return s;
  });

  var expStr = formatHumanDate_(pkg.expDate, settings.tz);
  var lines = [
    'Hi ' + pkg.client + '! Quick correction: entry ' + voidRef + ' (' + voidService + ') was logged by mistake and has been removed.',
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
    alert: 'Undid ' + voidRef + ' (' + voidService + '). Correction SMS ready.'
  };
}

// ============================================================================
// AUTOMATIC 2-MONTH & 1-MONTH EXPIRATION REMINDERS
// ============================================================================

function processReminders_(now, dryRun) {
  var settings = getSettings_();
  var packages = getPackages_(now);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pkgSheet = ss.getSheetByName(SHEET_PACKAGES);
  var logSheet = ss.getSheetByName(SHEET_LOG);

  var todayKey = dateKey_(now, settings.tz);
  var dueList = [];

  packages.forEach(function (pkg) {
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
        'Auto expiration reminder'
      ]);

      if (settings.emailCopy) {
        try {
          MailApp.sendEmail(
            settings.emailCopy,
            'Package Reminder Triggered: ' + pkg.client + ' (' + eventLabel + ')',
            'Reminder SMS prepared for ' + pkg.client + ' (' + pkg.phone + '):\n\n' + fullMessage
          );
        } catch (mailErr) {
          // Do not block SMS dispatch if email quota or address fails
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

  var rows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 10).getValues();
  rows.forEach(function (r) {
    var status = String(r[L_COL.STATUS - 1] || '').trim().toUpperCase();
    var slotNum = Number(r[L_COL.SLOT_NUM - 1]);
    if (status !== 'ACTIVE' || slotNum < 1 || slotNum > 3) return;
    var pkgId = String(r[L_COL.PKG_ID - 1] || '').trim();
    if (!pkgId) return;
    map[pkgId] = {
      ref: String(r[L_COL.REF - 1]),
      service: String(r[L_COL.EVENT - 1])
    };
  });
  return map;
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

function nextLogRef_() {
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
  var s = String(maxNum + 1);
  while (s.length < 3) s = '0' + s;
  return '#' + s;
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
