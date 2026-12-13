# Автоматизация абонементов на массаж (Google Sheets + Apple Shortcuts)

Система состоит из одной Google Таблицы (единая база с подотчётностью) и двух команд на iPhone жены:

1. **Кнопка «Log Massage» на главном экране iPhone.** Нажала, выбрала услугу (`Her Body Massage`, `His Body Massage` или `Facial Massage`), и скрипт сам записал визит с датой, временем и номером `Ref #001`, пересчитал остаток, а iPhone отправил аккуратное SMS женщине прямо с номера жены. В этом же меню есть пункты: отправить стартовые условия на 6 месяцев (`Send Welcome & 6-Mo Terms`), отправить текущий баланс (`Send Balance Summary`) и отменить ошибочный визит (`Undo Last`).
2. **Ежедневная тихая автоматизация в Apple Shortcuts.** Раз в день в 10:00 утра iPhone молча спрашивает таблицу, не подошёл ли срок напоминаний. Ровно за 2 месяца и за 1 месяц до конца абонемента (если остались неиспользованные сеансы) женщине автоматически уходит вежливое SMS с остатком. В остальные дни телефон ничего не делает.

---

## Шаг 1. Создайте Google Таблицу и вставьте скрипт

1. Откройте Google Sheets и создайте новую пустую таблицу (назовите, например, `Massage Packages`).
2. В верхнем меню откройте **Extensions -> Apps Script** (Расширения -> Apps Script).
3. Удалите всё, что есть в файле `Code.gs`, и вставьте код ниже целиком.
4. Нажмите иконку дискеты (**Save**) и назовите проект `Massage Tracker`.

```javascript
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
```

---

## Шаг 2. Автоматическая сборка вкладок и заполнение пакета

1. Закройте вкладку Apps Script или вернитесь в Google Таблицу и **обновите страницу** (`F5`).
2. Через 3 секунды в верхнем меню появится новый пункт **Massage Tracker**.
3. Нажмите **Massage Tracker -> 1. Setup / Repair Sheet**.
4. Google попросит разрешение на запуск скрипта: нажмите **Continue -> выберите аккаунт -> Advanced -> Go to Massage Tracker (unsafe) -> Allow**. (Это стандартное предупреждение для всех личных скриптов Google.)
5. Скрипт сам создаст три готовые вкладки (`Settings`, `Packages`, `Visit Log`), все формулы и пример пакета `PKG-001` на 8 + 8 + 4 сеанса.
6. Откройте вкладку **Settings**:
   - Скопируйте **Secret Token** (ячейка `B2`) в заметки, он понадобится для iPhone.
   - В `Therapist / Studio Name` (`B3`) впишите имя жены или название студии для подписи в конце SMS (например, `Elena`). Если оставить пустым, подписи не будет.
   - В `Email Copy For Reminders` (`B8`) можно вписать email жены, чтобы в день отправки 2-месячного или 1-месячного напоминания ей тоже падала копия на почту.
7. Откройте вкладку **Packages** и отредактируйте строку 2 (`PKG-001`):
   - `Client Name`: имя женщины (например, `Sarah`).
   - `Phone (SMS)`: **для теста сначала впишите ваш собственный номер телефона**, например `+13105550199` (формат ячейки уже текстовый, плюс не сломается). После проверки поменяете на номер клиентки.
   - `Start Date`: дата покупки абонемента (например, `2026-12-12`). Колонка `Expiration Date` сама посчитает дату через ровно 6 месяцев.
   - Слоты уже настроены: `Her Body Massage` (8), `His Body Massage` (8), `Facial Massage` (4).

> Чтобы позже добавить нового клиента с другим пакетом, просто заполните строку 3 (`PKG-002`, имя, телефон, дату старта и нужные лимиты; ненужные слоты поставьте `0`). Формулы уже скопированы вниз на 20 строк, и iPhone сам подхватит нового клиента.

---

## Шаг 3. Опубликуйте Web App (связь таблицы с iPhone)

1. Снова откройте **Extensions -> Apps Script**.
2. Справа вверху нажмите синюю кнопку **Deploy -> New deployment**.
3. Нажмите шестерёнку рядом с «Select type» и выберите **Web app**.
4. Заполните:
   - Description: `Massage Tracker v1`
   - Execute as: **Me**
   - Who has access: **Anyone** (защита идёт через ваш 24-символьный `Secret Token`, без него скрипт возвращает `Unauthorized`)
5. Нажмите **Deploy** и скопируйте длинную ссылку **Web app URL** (заканчивается на `/exec`).

**Быстрая проверка за 5 секунд прямо в браузере:**
Вставьте в адресную строку браузера:
`ВАШ_WEB_APP_URL?action=menu&token=ВАШ_SECRET_TOKEN`

Должен открыться чистый JSON с пунктами меню `Log: Her Body Massage (8/8 left)` и так далее. Если он появился, сервер готов.

---

## Шаг 4. Соберите кнопку «Log Massage» на iPhone жены

Откройте приложение **Shortcuts** (Команды) на iPhone, нажмите **+** (новая команда) и назовите её **Log Massage**. Добавьте по очереди 15 простых блоков:

1. **URL**: вставьте ваш `WEB_APP_URL`.
2. **Text** (Текст): вставьте ваш `Secret Token`. (Удобно переименовать, нажав на переменную, или просто выбирать `Text` ниже.)
3. **URL**: `URL` + `?action=menu&token=` + `Text` (просто вставьте саму ссылку `https://script.google.com/.../exec?action=menu&token=ВАШ_TOKEN` целиком, так ещё проще).
4. **Get Contents of URL** (Получить содержимое URL): оставьте `Method: GET`.
5. **Get Dictionary from Input** (Получить словарь из входных данных): из результата шага 4.
6. **Get Dictionary Value** (Получить значение словаря):
   - Get: `Value` for `ok` in `Dictionary` (шаг 5).
7. **If** (Если): `Dictionary Value` (шаг 6) `is not` `yes`:
   - Внутри ветки If добавьте **Get Dictionary Value** (`alert` из шага 5) -> **Show Alert** (Показать предупреждение) с этим значением -> **Stop This Shortcut** (Остановить команду).
8. **End If** (Конец Если).
9. **Get Dictionary Value**: `Value` for `items` in `Dictionary` (шаг 5).
10. **Choose from List** (Выбрать из списка): `Dictionary Value` (шаг 9), Prompt: `Select session or action`.
11. **Get Dictionary Value**: `Value` for `map` in `Dictionary` (шаг 5).
12. **Get Dictionary Value**: `Value` for `Chosen Item` (из шага 10) in `Dictionary Value` (шаг 11).
13. **Get Contents of URL**:
    - URL: ваш чистый `WEB_APP_URL` (из шага 1)
    - Нажмите стрелку **>** чтобы раскрыть настройки:
    - Method: **POST**
    - Request Body: **JSON**
    - Добавьте два текстовых поля (`Add new field -> Text`):
      - ключ `token` -> значение: ваш `Secret Token`
      - ключ `cmd` -> значение: `Dictionary Value` (результат шага 12)
14. **Get Dictionary from Input**: из результата шага 13.
15. **Get Dictionary Value**: `Value` for `send_sms` in `Dictionary` (шаг 14).
16. **If** `Dictionary Value` (шаг 15) `is` `yes`:
    - **Get Dictionary Value**: `phone` из шага 14.
    - **Get Dictionary Value**: `message` из шага 14.
    - **Send Message** (Отправить сообщение):
      - Message: `Dictionary Value` (`message`)
      - Recipients: `Dictionary Value` (`phone`)
      - Раскройте стрелку **>**: **Show When Run** (Показать при запуске) первую неделю оставьте **ON**, чтобы видеть текст глазами и жать синюю стрелку отправки. Когда убедитесь, что всё идеально, переключите в **OFF** для полного автомата.
    - **Get Dictionary Value**: `alert` из шага 14.
    - **Show Notification** (Показать уведомление): `Dictionary Value` (`alert`).
17. **Otherwise** (Иначе):
    - **Get Dictionary Value**: `alert` из шага 14.
    - **Show Alert** (Показать предупреждение): `Dictionary Value` (`alert`) (например, если сработала защита от двойного нажатия или кончились сеансы).
18. **End If**.

Вынесите команду на главный экран: откройте её -> нажмите стрелку **Share** внизу -> **Add to Home Screen** (На экран «Домой»).

---

## Шаг 5. Автоматические напоминания за 2 месяца и за 1 месяц

В приложении **Shortcuts** на iPhone перейдите на нижнюю вкладку **Automation** (Автоматизация) -> нажмите **+**:

1. Выберите **Time of Day** (Время суток).
2. Время: **10:00 AM**, повтор: **Daily** (Ежедневно).
3. Обязательно выберите **Run Immediately** (Запускать немедленно) и выключите `Notify When Run`. Нажмите **Next**.
4. Выберите **New Blank Automation** (Новая автоматизация) и добавьте 7 блоков:
   1. **Get Contents of URL**:
      - URL: ваш `WEB_APP_URL`
      - Method: **POST**
      - Request Body: **JSON**
      - Поле `token` (Text): ваш `Secret Token`
      - Поле `action` (Text): `reminders`
   2. **Get Dictionary from Input**: из шага 1.
   3. **Get Dictionary Value**: `count` из шага 2.
   4. **If** `Dictionary Value` (шаг 3) `is greater than` `0`:
      - **Get Dictionary Value**: `reminders` из шага 2.
      - **Repeat with Each** (Повторить с каждым) in `Dictionary Value` (`reminders`):
        - **Get Dictionary Value**: `phone` in `Repeat Item`
        - **Get Dictionary Value**: `message` in `Repeat Item`
        - **Send Message**: `[message]` to `[phone]`, стрелка **>** -> **Show When Run: OFF**
      - **End Repeat**
   5. **End If**

Готово. Ровно за 2 месяца и за 1 месяц до даты окончания абонемента (при условии, что неиспользованные сеансы ещё остались) iPhone сам отправит женщине SMS, запишет событие в `Visit Log` и отметит дату в колонках `2-Mo Reminder Sent` / `1-Mo Reminder Sent`, чтобы напоминание никогда не продублировалось.

---

## Примеры SMS, которые будет получать клиентка

**При покупке абонемента (Welcome & 6-Mo Terms):**
```text
Hi Sarah! Welcome to your Massage Package.

Included in your package:
• Her Body Massage: 8 sessions
• His Body Massage: 8 sessions
• Facial Massage: 4 sessions

Start date: Dec 12, 2026
Valid through: Jun 12, 2027 (6 months)

After each visit, you will receive a quick text receipt with your updated balance.

Warmly,
Elena
```

**После визита мужа (уходит женщине):**
```text
Hi Sarah! Thank you for your visit today.

Session recorded: His Body Massage (#1 of 8)
Date: Dec 12, 2026 at 2:20 PM
Ref: #002

Remaining balance:
• Her Body Massage: 8 of 8 left
• His Body Massage: 7 of 8 left
• Facial Massage: 4 of 4 left

Package valid through: Jun 12, 2027

Warmly,
Elena
```

**За 2 месяца до окончания (автоматически):**
```text
Hi Sarah! Friendly reminder that your massage package is valid for 2 more months (through Jun 12, 2027).

Remaining balance:
• Her Body Massage: 7 of 8 left
• His Body Massage: 7 of 8 left

Let me know whenever you would like to schedule your next sessions!

Warmly,
Elena
```

**За 1 месяц до окончания (автоматически):**
```text
Hi Sarah! Friendly reminder that 1 month remains on your massage package (valid through Jun 12, 2027).

Remaining balance:
• Her Body Massage: 7 of 8 left
• His Body Massage: 7 of 8 left

Please reach out soon so we can reserve convenient times before your package expires!

Warmly,
Elena
```

---

## Чеклист проверки перед живым запуском

Проведите один тестовый прогон со своим номером телефона в `Packages`:
1. Нажмите иконку `Log Massage` на iPhone -> выберите `Send Welcome & 6-Mo Terms` -> убедитесь, что пришло SMS с верными 8 + 8 + 4 и датой через 6 месяцев.
2. Спишите `His Body Massage` -> проверьте SMS и новую строку в `Visit Log`, а также обновлённый остаток в `Packages`.
3. Сразу попробуйте списать `His Body Massage` второй раз -> должен выскочить алерт `Duplicate blocked`.
4. Нажмите `Undo Last` -> строка в `Visit Log` станет `VOID`, остаток вернётся к 8/8.
5. Удалите тестовые строки из `Visit Log` (оставьте только шапку строки 1), впишите реальное имя и номер клиентки в `Packages`, и система готова к работе.
