const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');

function createGasSandbox() {
  const sheets = {};
  const sheetOrder = [];
  const emailsSent = [];

  class MockRange {
    constructor(sheet, r, c, nr, nc) {
      this.sheet = sheet;
      this.r = r;
      this.c = c;
      this.nr = nr;
      this.nc = nc;
    }
    setValues(vals) {
      for (let i = 0; i < vals.length; i++) {
        const rr = this.r - 1 + i;
        while (this.sheet.rows.length <= rr) this.sheet.rows.push([]);
        for (let j = 0; j < vals[i].length; j++) {
          const cc = this.c - 1 + j;
          this.sheet.rows[rr][cc] = vals[i][j];
        }
      }
      if (this.sheet.rows.length > this.sheet.maxRows) {
        this.sheet.maxRows = this.sheet.rows.length;
      }
      return this;
    }
    setValue(v) { return this.setValues([[v]]); }
    setFormula(f) { return this.setValue(f); }
    getValues() {
      const out = [];
      for (let i = 0; i < this.nr; i++) {
        const rr = this.r - 1 + i;
        const row = [];
        for (let j = 0; j < this.nc; j++) {
          const cc = this.c - 1 + j;
          const val = (this.sheet.rows[rr] && this.sheet.rows[rr][cc] !== undefined) ? this.sheet.rows[rr][cc] : '';
          if (typeof val === 'string' && val.startsWith('=IF(D')) {
            row.push('');
          } else {
            row.push(val);
          }
        }
        out.push(row);
      }
      return out;
    }
    setNumberFormat() { return this; }
    setFontWeight() { return this; }
    setBackground() { return this; }
    setFontColor() { return this; }
    setDataValidation() { return this; }
  }

  class MockSheet {
    constructor(name) {
      this.name = name;
      this.rows = [];
      this.maxRows = 500;
    }
    getLastRow() { return this.rows.length; }
    getMaxRows() { return this.maxRows; }
    insertRowsAfter(_after, howMany) { this.maxRows += howMany; }
    getRange(r, c, nr = 1, nc = 1) { return new MockRange(this, r, c, nr, nc); }
    appendRow(arr) {
      this.rows.push(arr.slice());
      if (this.rows.length > this.maxRows) this.maxRows = this.rows.length;
    }
    setColumnWidth() {}
    setFrozenRows() {}
    autoResizeColumns() {}
  }

  const ss = {
    getSpreadsheetTimeZone: () => 'America/Los_Angeles',
    getSheetByName: (name) => sheets[name] || null,
    insertSheet: (name) => {
      const s = new MockSheet(name);
      sheets[name] = s;
      sheetOrder.push(s);
      return s;
    },
    getSheets: () => sheetOrder.slice(),
    deleteSheet: (s) => {
      delete sheets[s.name];
      const idx = sheetOrder.indexOf(s);
      if (idx >= 0) sheetOrder.splice(idx, 1);
    }
  };
  ss.insertSheet('Sheet1');

  const formatDate = (date, tz, pattern) => {
    const d = new Date(date);
    const parts = new Intl.DateTimeFormat('en-US', {
      timeZone: tz || 'America/Los_Angeles',
      year: 'numeric',
      month: 'short',
      day: 'numeric',
      hour: 'numeric',
      minute: '2-digit',
      second: '2-digit',
      hour12: true
    }).formatToParts(d);
    const numParts = new Intl.DateTimeFormat('en-CA', {
      timeZone: tz || 'America/Los_Angeles',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false
    }).formatToParts(d);
    const map = {};
    parts.forEach(p => map[p.type] = p.value);
    const nmap = {};
    numParts.forEach(p => nmap[p.type] = p.value);
    const hh24 = nmap.hour === '24' ? '00' : nmap.hour;

    if (pattern === 'yyyy-MM-dd') return `${nmap.year}-${nmap.month}-${nmap.day}`;
    if (pattern === 'yyyy-MM-dd HH:mm') return `${nmap.year}-${nmap.month}-${nmap.day} ${hh24}:${nmap.minute}`;
    if (pattern === 'yyyy-MM-dd HH:mm:ss') return `${nmap.year}-${nmap.month}-${nmap.day} ${hh24}:${nmap.minute}:${nmap.second}`;
    if (pattern === 'MMM d, yyyy') return `${map.month} ${map.day}, ${map.year}`;
    if (pattern === 'MMM d, h:mm a') return `${map.month} ${map.day}, ${map.hour}:${map.minute} ${map.dayPeriod}`;
    if (pattern === 'h:mm a') return `${map.hour}:${map.minute} ${map.dayPeriod}`;
    throw new Error('Unsupported formatDate pattern in mock: ' + pattern);
  };

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Number,
    String,
    Boolean,
    parseInt,
    isNaN,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      flush: () => {},
      newDataValidation: () => ({
        requireValueInList: () => ({ build: () => ({}) })
      }),
      getUi: () => ({
        ButtonSet: { OK: 'OK' },
        createMenu: () => ({ addItem() { return this; }, addToUi() {} }),
        alert: () => {}
      })
    },
    HtmlService: {
      createHtmlOutput: (html) => ({
        _html: html,
        setTitle() { return this; },
        addMetaTag() { return this; },
        getContent() { return this._html; }
      })
    },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({
        _txt: txt,
        setMimeType() { return this; },
        getContent() { return this._txt; }
      })
    },
    Utilities: { formatDate },
    MailApp: {
      sendEmail: (to, subject, body) => emailsSent.push({ to, subject, body })
    },
    _sheets: sheets,
    _emailsSent: emailsSent
  };

  const code = fs.readFileSync(path.join(__dirname, '..', 'src', 'Code.gs'), 'utf8');
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox);
  return sandbox;
}

const sb = createGasSandbox();

// 1. Setup creates 3 sheets, pre-configures Olga (8+8+6), removes Sheet1
sb.setupSpreadsheet();
assert.ok(sb._sheets['Settings'], 'Settings sheet created');
assert.ok(sb._sheets['Packages'], 'Packages sheet created');
assert.ok(sb._sheets['Visit Log'], 'Visit Log sheet created');
assert.ok(!sb._sheets['Sheet1'], 'Default empty Sheet1 removed');
assert.strictEqual(sb._sheets['Packages'].rows[1][1], 'Olga', 'Default client is Olga');
assert.strictEqual(sb._sheets['Packages'].rows[1][14], 6, 'Default Facial total is 6');

const token = sb._sheets['Settings'].rows[1][1];
assert.strictEqual(token.length, 24, 'Token generated');
sb._sheets['Settings'].rows[2][1] = 'Daryna';
sb._sheets['Settings'].rows[7][1] = 'sdaryna88@icloud.com';

sb._sheets['Packages'].rows[1][2] = '(773) 676-4769';
sb._sheets['Packages'].rows[1][3] = '2026-12-12';

// 2. Unauthorized token rejected
const badAuth = sb.handleRequest_({ token: 'wrong', action: 'menu' }, new Date('2026-12-12T20:00:00Z'));
assert.strictEqual(badAuth.ok, 'no');
assert.match(badAuth.alert, /Unauthorized/);

// 3. Calendar month arithmetic edge cases
assert.strictEqual(sb.addMonthsToKey_('2026-08-31', 6), '2027-02-28');
assert.strictEqual(sb.addMonthsToKey_('2027-08-31', 6), '2028-02-29');
assert.strictEqual(sb.addMonthsToKey_('2027-06-12', -2), '2027-04-12');
assert.strictEqual(sb.addMonthsToKey_('2027-06-12', -1), '2027-05-12');
assert.strictEqual(sb.addMonthsToKey_('2027-03-31', -1), '2027-02-28');

// 4. Menu includes single slots + all 4 combos (Her+His, Her+Facial, His+Facial, All 3)
const t0 = new Date('2026-12-12T22:15:00Z');
const menu0 = sb.handleRequest_({ token, action: 'menu' }, t0);
assert.strictEqual(menu0.ok, 'yes');
assert.deepStrictEqual(Array.from(menu0.items), [
  'Log: Her Body Massage (8/8 left)',
  'Log: His Body Massage (8/8 left)',
  'Log: Facial Massage (6/6 left)',
  'Log Combo: Her + His',
  'Log Combo: Her + Facial',
  'Log Combo: His + Facial',
  'Log Combo: All 3 (Her + His + Facial)',
  'Send Balance Summary',
  'Send Welcome & 6-Mo Terms'
]);
assert.strictEqual(menu0.map['Log Combo: Her + His'], 'log|PKG-001|1,2');
assert.strictEqual(menu0.map['Log Combo: Her + Facial'], 'log|PKG-001|1,3');
assert.strictEqual(menu0.map['Log Combo: His + Facial'], 'log|PKG-001|2,3');
assert.strictEqual(menu0.map['Log Combo: All 3 (Her + His + Facial)'], 'log|PKG-001|1,2,3');

// 5. Welcome SMS for Olga
const welcomeRes = sb.handleRequest_({ token, cmd: menu0.map['Send Welcome & 6-Mo Terms'] }, t0);
assert.strictEqual(welcomeRes.ok, 'yes');
assert.strictEqual(welcomeRes.phone, '+17736764769');
assert.match(welcomeRes.message, /Hi Olga! Welcome to your Massage Package\./);
assert.match(welcomeRes.message, /Facial Massage: 6 sessions/);
assert.match(welcomeRes.message, /Valid through: Jun 12, 2027 \(6 months\)/);
assert.match(welcomeRes.message, /Warmly,\nDaryna/);

// 6. Combo logging: Her Body + His Body in ONE visit & ONE SMS (also tests deduplication & sorting: "2,1,2")
const combo1 = sb.handleRequest_({ token, cmd: 'log|PKG-001|2,1,2' }, new Date('2026-12-12T22:20:00Z'));
assert.strictEqual(combo1.ok, 'yes');
assert.strictEqual(combo1.send_sms, 'yes');
assert.strictEqual(combo1.phone, '+17736764769');
assert.strictEqual(combo1.ref, '#002, #003');
assert.match(combo1.message, /Sessions recorded:\n• Her Body Massage \(#1 of 8\)\n• His Body Massage \(#1 of 8\)/);
assert.match(combo1.message, /Ref: #002, #003/);
assert.match(combo1.message, /Her Body Massage: 7 of 8 left/);
assert.match(combo1.message, /His Body Massage: 7 of 8 left/);
assert.match(combo1.message, /Facial Massage: 6 of 6 left/);

// 7. Atomic duplicate guard on combo: trying Her + Facial 1 min later MUST block cleanly without logging Facial!
const rowsBeforeDup = sb._sheets['Visit Log'].rows.length;
const dupCombo = sb.handleRequest_({ token, cmd: 'log|PKG-001|1,3' }, new Date('2026-12-12T22:21:00Z'));
assert.strictEqual(dupCombo.ok, 'no');
assert.strictEqual(dupCombo.send_sms, 'no');
assert.match(dupCombo.alert, /Duplicate blocked: Her Body Massage/);
assert.strictEqual(sb._sheets['Visit Log'].rows.length, rowsBeforeDup, 'No partial row written when combo blocked');

// 8. Logging Facial alone 1 min later IS allowed (slot 3 wasn't logged yet)
const singleFacial = sb.handleRequest_({ token, cmd: 'log|PKG-001|3' }, new Date('2026-12-12T22:21:00Z'));
assert.strictEqual(singleFacial.ok, 'yes');
assert.match(singleFacial.message, /Session recorded: Facial Massage \(#1 of 6\)/);
assert.match(singleFacial.message, /Ref: #004/);
assert.match(singleFacial.message, /Facial Massage: 5 of 6 left/);

// 9. Undo last single visit (#004 Facial) restores Facial back to 6/6
const undoSingle = sb.handleRequest_({ token, cmd: 'undo|PKG-001|0' }, new Date('2026-12-12T22:25:00Z'));
assert.strictEqual(undoSingle.ok, 'yes');
assert.match(undoSingle.message, /entry #004 \(Facial Massage\) was logged by mistake/);
assert.match(undoSingle.message, /Facial Massage: 6 of 6 left/);

// 10. Now the last active visit is the combo (#002+#003)! Menu & state show combo Undo
const menuAfterSingleUndo = sb.handleRequest_({ token, action: 'menu' }, new Date('2026-12-12T22:26:00Z'));
assert.ok(
  menuAfterSingleUndo.items.some(x => x.includes('Undo Last (#002+#003: Her Body Massage + His Body Massage)')),
  'Combo Undo label shown in menu'
);
const stateComboUndo = sb.webGetState(token);
assert.strictEqual(stateComboUndo.packages[0].lastVisit.label, '#002+#003');
assert.strictEqual(stateComboUndo.packages[0].lastVisit.count, 2);

// 11. Running Undo voids BOTH #002 and #003 in one shot & sends ONE correction SMS!
const undoCombo = sb.handleRequest_({ token, cmd: 'undo|PKG-001|0' }, new Date('2026-12-12T22:26:00Z'));
assert.strictEqual(undoCombo.ok, 'yes');
assert.match(undoCombo.message, /entries #002, #003 \(Her Body Massage \+ His Body Massage\) were logged by mistake/);
assert.match(undoCombo.message, /Her Body Massage: 8 of 8 left/);
assert.match(undoCombo.message, /His Body Massage: 8 of 8 left/);
assert.match(undoCombo.message, /Facial Massage: 6 of 6 left/);

// 12. Test All-3 combo (Her + His + Facial) in ONE SMS!
const all3 = sb.handleRequest_({ token, cmd: 'log|PKG-001|1,2,3' }, new Date('2026-12-16T22:00:00Z'));
assert.strictEqual(all3.ok, 'yes');
assert.match(all3.message, /Sessions recorded:\n• Her Body Massage \(#1 of 8\)\n• His Body Massage \(#1 of 8\)\n• Facial Massage \(#1 of 6\)/);
assert.match(all3.message, /Her Body Massage: 7 of 8 left/);
assert.match(all3.message, /His Body Massage: 7 of 8 left/);
assert.match(all3.message, /Facial Massage: 5 of 6 left/);

// 13. Test Her + Facial combo and His + Facial combo on later days
const herFacial = sb.handleRequest_({ token, cmd: 'log|PKG-001|1,3' }, new Date('2026-12-20T22:00:00Z'));
assert.strictEqual(herFacial.ok, 'yes');
assert.match(herFacial.message, /• Her Body Massage \(#2 of 8\)\n• Facial Massage \(#2 of 6\)/);
assert.match(herFacial.message, /Her Body Massage: 6 of 8 left/);
assert.match(herFacial.message, /Facial Massage: 4 of 6 left/);

const hisFacial = sb.handleRequest_({ token, cmd: 'log|PKG-001|2,3' }, new Date('2026-12-24T22:00:00Z'));
assert.strictEqual(hisFacial.ok, 'yes');
assert.match(hisFacial.message, /• His Body Massage \(#2 of 8\)\n• Facial Massage \(#3 of 6\)/);
assert.match(hisFacial.message, /His Body Massage: 6 of 8 left/);
assert.match(hisFacial.message, /Facial Massage: 3 of 6 left/);

// 14. Exhaust remaining 3 Facials, then verify combo Her + Facial is atomically blocked (Her NOT deducted!)
for (let i = 0; i < 3; i++) {
  const r = sb.handleRequest_({ token, cmd: 'log|PKG-001|3' }, new Date(Date.UTC(2027, 0, 10 + i, 20, 0, 0)));
  assert.strictEqual(r.ok, 'yes');
}
const rowsBeforeOver = sb._sheets['Visit Log'].rows.length;
const overCombo = sb.handleRequest_({ token, cmd: 'log|PKG-001|1,3' }, new Date('2027-01-20T20:00:00Z'));
assert.strictEqual(overCombo.ok, 'no');
assert.match(overCombo.alert, /No sessions remaining for Facial Massage/);
assert.strictEqual(sb._sheets['Visit Log'].rows.length, rowsBeforeOver, 'Her Body was NOT deducted when Facial exhausted');

// Menu should now ONLY offer "Log Combo: Her + His" (no Facial combos!)
const menuNoFacial = sb.handleRequest_({ token, action: 'menu' }, new Date('2027-01-20T20:00:00Z'));
const comboMenuItems = Array.from(menuNoFacial.items).filter(x => x.startsWith('Log Combo:'));
assert.deepStrictEqual(comboMenuItems, ['Log Combo: Her + His']);

// 15. Invalid / empty slot input rejected cleanly
assert.strictEqual(sb.handleRequest_({ token, cmd: 'log|PKG-001|' }, new Date('2027-01-21T20:00:00Z')).ok, 'no');
assert.strictEqual(sb.handleRequest_({ token, cmd: 'log|PKG-001|99' }, new Date('2027-01-21T20:00:00Z')).ok, 'no');

// 16. Reminders before 2-month mark -> 0
assert.strictEqual(sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-11T18:00:00Z')).count, 0);

// 17. Exactly 2 months before expiry -> 2_MONTHS reminder
const rem2m = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-12T18:00:00Z'));
assert.strictEqual(rem2m.count, 1);
assert.strictEqual(rem2m.reminders[0].type, '2_MONTHS');
assert.match(rem2m.reminders[0].message, /Hi Olga! Friendly reminder that your massage package is valid for 2 more months/);
assert.ok(!rem2m.reminders[0].message.includes('Facial Massage'), 'Completed Facial omitted');

// 18. Next day -> NOT sent again; 1-month mark -> sent via panel button; next day -> NOT sent again
assert.strictEqual(sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-13T18:00:00Z')).count, 0);
const rem1mBtn = sb.handleRequest_({ token, cmd: 'send_due_reminder|PKG-001|0' }, new Date('2027-05-12T18:00:00Z'));
assert.strictEqual(rem1mBtn.ok, 'yes');
assert.match(rem1mBtn.message, /1 month remains on your massage package/);
assert.strictEqual(sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-05-13T18:00:00Z')).count, 0);

// 19. Expired package -> combo logging blocked
const afterExp = sb.handleRequest_({ token, cmd: 'log|PKG-001|1,2' }, new Date('2027-06-13T18:00:00Z'));
assert.strictEqual(afterExp.ok, 'no');
assert.match(afterExp.alert, /Package expired on Jun 12, 2027/);

// 20. Skipped 2-month window with Date object in EXP_DATE + completed package gets no reminder
sb._sheets['Packages'].rows[2][0] = 'PKG-002';
sb._sheets['Packages'].rows[2][1] = 'Anna';
sb._sheets['Packages'].rows[2][2] = '+15551112222';
sb._sheets['Packages'].rows[2][3] = new Date('2026-12-12T08:00:00Z');
sb._sheets['Packages'].rows[2][4] = new Date('2027-06-12T07:00:00Z');
sb._sheets['Packages'].rows[2][5] = 'Body Massage';
sb._sheets['Packages'].rows[2][6] = 2;
sb._sheets['Packages'].rows[2][10] = 0;
sb._sheets['Packages'].rows[2][14] = 0;
sb._sheets['Packages'].rows[2][17] = 'Active';

const remSkipped = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-05-20T18:00:00Z'));
assert.strictEqual(remSkipped.count, 1);
assert.strictEqual(remSkipped.reminders[0].type, '1_MONTH');
assert.strictEqual(sb._sheets['Packages'].rows[2][18], 'Skipped');

sb._sheets['Packages'].rows[3][0] = 'PKG-003';
sb._sheets['Packages'].rows[3][1] = 'Kate';
sb._sheets['Packages'].rows[3][2] = '+15553334444';
sb._sheets['Packages'].rows[3][3] = '2026-12-12';
sb._sheets['Packages'].rows[3][5] = 'Body Massage';
sb._sheets['Packages'].rows[3][6] = 1;
sb._sheets['Packages'].rows[3][10] = 0;
sb._sheets['Packages'].rows[3][14] = 0;
sb._sheets['Packages'].rows[3][17] = 'Active';
sb.handleRequest_({ token, cmd: 'log|PKG-003|1' }, new Date('2027-01-05T18:00:00Z'));
assert.strictEqual(sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-15T18:00:00Z')).count, 0);

// 21. doPost JSON entrypoint with combo
const postRes = JSON.parse(sb.doPost({
  postData: { contents: JSON.stringify({ token, cmd: 'balance|PKG-001|0' }) }
}).getContent());
assert.strictEqual(postRes.ok, 'yes');

// 22. Mobile Web Panel HTML render + embedded JS syntax check + live helper logic check
const htmlOut = sb.doGet({ parameter: { token } }).getContent();
assert.match(htmlOut, /Massage Package Tracker/);
assert.match(htmlOut, /data-combo-pkg/);
assert.match(htmlOut, /data-toggle-pkg/);
const scriptMatch = htmlOut.match(/<script>([\s\S]*?)<\/script>/);
assert.ok(scriptMatch, 'Mobile panel includes inline script');
new Function(scriptMatch[1]);

// Execute embedded client helpers in minimal DOM mock to verify combo pills & button labels!
const domEls = {
  title: { textContent: '' },
  alertArea: { innerHTML: '' },
  smsArea: { innerHTML: '', appendChild() {} },
  mainArea: { innerHTML: '', addEventListener() {} }
};
const uiSandbox = {
  console,
  parseInt,
  Math,
  String,
  encodeURIComponent,
  window: { scrollTo() {} },
  document: {
    getElementById: (id) => domEls[id],
    querySelectorAll: () => [],
    createElement: () => ({ className: '', innerHTML: '' })
  },
  google: {
    script: {
      run: {
        withSuccessHandler(cb) {
          this._ok = cb;
          return this;
        },
        withFailureHandler() { return this; },
        webGetState() {
          this._ok({
            ok: 'yes',
            studioName: 'Daryna',
            packages: [{
              id: 'PKG-001',
              client: 'Olga',
              phone: '+17736764769',
              expStr: 'Jun 12, 2027',
              isExpired: false,
              slots: [
                { num: 1, name: 'Her Body Massage', total: 8, used: 1, left: 7 },
                { num: 2, name: 'His Body Massage', total: 8, used: 1, left: 7 },
                { num: 3, name: 'Facial Massage', total: 6, used: 0, left: 6 }
              ],
              lastVisit: { label: '#002+#003', service: 'Her Body Massage + His Body Massage' },
              dueReminder: null
            }],
            recentLogs: []
          });
        }
      }
    }
  }
};
vm.createContext(uiSandbox);
vm.runInContext(scriptMatch[1], uiSandbox);
assert.match(domEls.mainArea.innerHTML, /Her \+ His/);
assert.match(domEls.mainArea.innerHTML, /Her \+ Facial/);
assert.match(domEls.mainArea.innerHTML, /His \+ Facial/);
assert.match(domEls.mainArea.innerHTML, /All 3/);
assert.match(domEls.mainArea.innerHTML, /Select services above/);
assert.match(domEls.mainArea.innerHTML, /Undo #002\+#003/);

// Simulate picking Her + His combo -> primary button updates to "Log & Send SMS (Her + His)" with cmd log|PKG-001|1,2
vm.runInContext('SELECTED["PKG-001"]={1:true,2:true}; renderPackages();', uiSandbox);
assert.match(domEls.mainArea.innerHTML, /Log &amp; Send SMS \(Her \+ His\)/);
assert.match(domEls.mainArea.innerHTML, /data-cmd="log\|PKG-001\|1,2"/);

// Simulate picking All 3 -> primary button updates to "Log & Send SMS (All 3)" with cmd log|PKG-001|1,2,3
vm.runInContext('SELECTED["PKG-001"]={1:true,2:true,3:true}; renderPackages();', uiSandbox);
assert.match(domEls.mainArea.innerHTML, /Log &amp; Send SMS \(All 3\)/);
assert.match(domEls.mainArea.innerHTML, /data-cmd="log\|PKG-001\|1,2,3"/);

// 23. Re-running setupSpreadsheet() preserves token and data
sb.setupSpreadsheet();
assert.strictEqual(sb._sheets['Settings'].rows[1][1], token);
assert.strictEqual(sb._sheets['Packages'].rows[1][1], 'Olga');

console.log('ALL 23 TESTS PASSED!');
console.log('\n--- Sample Combined Visit SMS (Her + His) ---\n' + combo1.message);
console.log('\n--- Sample Combined Visit SMS (All 3) ---\n' + all3.message);
console.log('\n--- Sample Combo Undo SMS ---\n' + undoCombo.message);
