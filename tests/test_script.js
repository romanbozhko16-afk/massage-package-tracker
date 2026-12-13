const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');

// Minimal realistic Google Apps Script mock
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
          // Evaluate simple formula placeholders for EDATE if needed
          if (typeof val === 'string' && val.startsWith('=IF(D')) {
            row.push(''); // let script fallback compute from Start Date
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
    }
    getLastRow() { return this.rows.length; }
    getRange(r, c, nr = 1, nc = 1) { return new MockRange(this, r, c, nr, nc); }
    appendRow(arr) { this.rows.push(arr.slice()); }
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

// 1. Setup creates 3 sheets and removes empty Sheet1
sb.setupSpreadsheet();
assert.ok(sb._sheets['Settings'], 'Settings sheet created');
assert.ok(sb._sheets['Packages'], 'Packages sheet created');
assert.ok(sb._sheets['Visit Log'], 'Visit Log sheet created');
assert.ok(!sb._sheets['Sheet1'], 'Default empty Sheet1 removed');

// Configure realistic couple package: Sarah, start 2026-12-12, 8 Her Body + 8 His Body + 4 Facial
const token = sb._sheets['Settings'].rows[1][1];
assert.strictEqual(token.length, 24, 'Token generated');
sb._sheets['Settings'].rows[2][1] = 'Elena'; // studio signature
sb._sheets['Settings'].rows[7][1] = 'elena@example.com'; // email copy

sb._sheets['Packages'].rows[1][1] = 'Sarah';
sb._sheets['Packages'].rows[1][2] = '(310) 555-0199'; // test phone normalization!
sb._sheets['Packages'].rows[1][3] = '2026-12-12';

// 2. Unauthorized token rejected
const badAuth = sb.handleRequest_({ token: 'wrong', action: 'menu' }, new Date('2026-12-12T20:00:00Z'));
assert.strictEqual(badAuth.ok, 'no');
assert.match(badAuth.alert, /Unauthorized/);

// 3. Calendar month arithmetic edge cases (DST / end-of-month clamping)
assert.strictEqual(sb.addMonthsToKey_('2026-08-31', 6), '2027-02-28');
assert.strictEqual(sb.addMonthsToKey_('2027-08-31', 6), '2028-02-29'); // leap year 2028!
assert.strictEqual(sb.addMonthsToKey_('2027-06-12', -2), '2027-04-12');
assert.strictEqual(sb.addMonthsToKey_('2027-06-12', -1), '2027-05-12');
assert.strictEqual(sb.addMonthsToKey_('2027-03-31', -1), '2027-02-28');

// 4. Menu ordering & no Undo before first visit
const t0 = new Date('2026-12-12T22:15:00Z'); // Dec 12, 2026 2:15 PM PST
const menu0 = sb.handleRequest_({ token, action: 'menu' }, t0);
assert.strictEqual(menu0.ok, 'yes');
assert.deepStrictEqual(Array.from(menu0.items), [
  'Log: Her Body Massage (8/8 left)',
  'Log: His Body Massage (8/8 left)',
  'Log: Facial Massage (4/4 left)',
  'Send Balance Summary',
  'Send Welcome & 6-Mo Terms'
]);

// 5. Welcome SMS with 6-month terms
const welcomeRes = sb.handleRequest_({ token, cmd: menu0.map['Send Welcome & 6-Mo Terms'] }, t0);
assert.strictEqual(welcomeRes.ok, 'yes');
assert.strictEqual(welcomeRes.send_sms, 'yes');
assert.strictEqual(welcomeRes.phone, '+13105550199');
assert.match(welcomeRes.message, /Her Body Massage: 8 sessions/);
assert.match(welcomeRes.message, /His Body Massage: 8 sessions/);
assert.match(welcomeRes.message, /Facial Massage: 4 sessions/);
assert.match(welcomeRes.message, /Valid through: Jun 12, 2027 \(6 months\)/);
assert.match(welcomeRes.message, /Warmly,\nElena/);

// 6. Log His Body Massage #1 of 8 -> SMS still goes ONLY to Sarah (+13105550199)
const log1 = sb.handleRequest_({ token, cmd: 'log|PKG-001|2' }, new Date('2026-12-12T22:20:00Z'));
assert.strictEqual(log1.ok, 'yes');
assert.strictEqual(log1.send_sms, 'yes');
assert.strictEqual(log1.phone, '+13105550199');
assert.match(log1.message, /Session recorded: His Body Massage \(#1 of 8\)/);
assert.match(log1.message, /Her Body Massage: 8 of 8 left/);
assert.match(log1.message, /His Body Massage: 7 of 8 left/);
assert.match(log1.message, /Facial Massage: 4 of 4 left/);
assert.match(log1.message, /Package valid through: Jun 12, 2027/);

// 7. Duplicate tap on SAME slot within 3 min -> BLOCKED!
const dup = sb.handleRequest_({ token, cmd: 'log|PKG-001|2' }, new Date('2026-12-12T22:21:00Z'));
assert.strictEqual(dup.ok, 'no');
assert.strictEqual(dup.send_sms, 'no');
assert.match(dup.alert, /Duplicate blocked/);

// 8. Different slot (Her Body or Facial) 1 min later -> ALLOWED! (couple came together)
const log2 = sb.handleRequest_({ token, cmd: 'log|PKG-001|1' }, new Date('2026-12-12T22:21:00Z'));
assert.strictEqual(log2.ok, 'yes');
assert.match(log2.message, /Session recorded: Her Body Massage \(#1 of 8\)/);
assert.match(log2.message, /Her Body Massage: 7 of 8 left/);
assert.match(log2.message, /His Body Massage: 7 of 8 left/);

const log3 = sb.handleRequest_({ token, cmd: 'log|PKG-001|3' }, new Date('2026-12-12T22:21:30Z'));
assert.strictEqual(log3.ok, 'yes');
assert.match(log3.message, /Session recorded: Facial Massage \(#1 of 4\)/);
assert.match(log3.message, /Facial Massage: 3 of 4 left/);

// 9. Menu now shows contextual Undo Last pointing to Facial (#004)
const menu1 = sb.handleRequest_({ token, action: 'menu' }, new Date('2026-12-12T22:25:00Z'));
assert.ok(menu1.items.some(x => x.includes('Undo Last (#004: Facial Massage)')), 'Contextual undo shown');

// 10. Undo last visit voids #004 and restores Facial back to 4 of 4
const undoRes = sb.handleRequest_({ token, cmd: 'undo|PKG-001|0' }, new Date('2026-12-12T22:25:00Z'));
assert.strictEqual(undoRes.ok, 'yes');
assert.match(undoRes.message, /Quick correction: entry #004 \(Facial Massage\)/);
assert.match(undoRes.message, /Facial Massage: 4 of 4 left/);

// 11. Exhaust all 4 Facials, verify 5th attempt is blocked
for (let i = 0; i < 4; i++) {
  const r = sb.handleRequest_({ token, cmd: 'log|PKG-001|3' }, new Date(Date.UTC(2027, 0, 10 + i, 20, 0, 0)));
  assert.strictEqual(r.ok, 'yes');
}
const overFacial = sb.handleRequest_({ token, cmd: 'log|PKG-001|3' }, new Date('2027-01-20T20:00:00Z'));
assert.strictEqual(overFacial.ok, 'no');
assert.match(overFacial.alert, /No sessions remaining for Facial Massage/);

// 12. Reminders: Before 2-month mark (Apr 11, 2027) -> 0 reminders
const remEarly = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-11T18:00:00Z'));
assert.strictEqual(remEarly.count, 0);

// 13. Reminders: Exactly 2 months before Jun 12, 2027 (Apr 12, 2027) -> 2_MONTHS reminder sent!
const rem2m = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-12T18:00:00Z'));
assert.strictEqual(rem2m.count, 1);
assert.strictEqual(rem2m.reminders[0].type, '2_MONTHS');
assert.match(rem2m.reminders[0].message, /valid for 2 more months \(through Jun 12, 2027\)/);
assert.match(rem2m.reminders[0].message, /Her Body Massage: 7 of 8 left/);
assert.match(rem2m.reminders[0].message, /His Body Massage: 7 of 8 left/);
assert.ok(!rem2m.reminders[0].message.includes('Facial Massage'), 'Completed Facial omitted from reminder');
assert.strictEqual(sb._emailsSent.length, 1, 'Optional email copy sent');

// 14. Same day / next day -> NOT sent again!
const rem2mAgain = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-13T18:00:00Z'));
assert.strictEqual(rem2mAgain.count, 0);

// 15. Exactly 1 month before Jun 12, 2027 (May 12, 2027) -> 1_MONTH reminder sent!
const rem1m = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-05-12T18:00:00Z'));
assert.strictEqual(rem1m.count, 1);
assert.strictEqual(rem1m.reminders[0].type, '1_MONTH');
assert.match(rem1m.reminders[0].message, /1 month remains on your massage package \(valid through Jun 12, 2027\)/);

// 16. Next day -> NOT sent again!
const rem1mAgain = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-05-13T18:00:00Z'));
assert.strictEqual(rem1mAgain.count, 0);

// 17. Expired package (Jun 13, 2027) -> logging blocked!
const afterExp = sb.handleRequest_({ token, cmd: 'log|PKG-001|1' }, new Date('2027-06-13T18:00:00Z'));
assert.strictEqual(afterExp.ok, 'no');
assert.match(afterExp.alert, /Package expired on Jun 12, 2027/);

// 18. Test "skipped 2-month window" with real Date object in EXP_DATE & "fully completed package gets NO reminder"
sb._sheets['Packages'].rows[2][0] = 'PKG-002';
sb._sheets['Packages'].rows[2][1] = 'Anna';
sb._sheets['Packages'].rows[2][2] = '+15551112222';
sb._sheets['Packages'].rows[2][3] = new Date('2026-12-12T08:00:00Z'); // midnight PST
sb._sheets['Packages'].rows[2][4] = new Date('2027-06-12T07:00:00Z'); // midnight PDT (real Google Sheets EDATE result!)
sb._sheets['Packages'].rows[2][5] = 'Body Massage';
sb._sheets['Packages'].rows[2][6] = 2;
sb._sheets['Packages'].rows[2][10] = 0;
sb._sheets['Packages'].rows[2][14] = 0;
sb._sheets['Packages'].rows[2][17] = 'Active';
// Jump straight to May 20 (inside 1-month window, 2-month was never sent)
const remSkipped = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-05-20T18:00:00Z'));
assert.strictEqual(remSkipped.count, 1);
assert.strictEqual(remSkipped.reminders[0].package_id, 'PKG-002');
assert.strictEqual(remSkipped.reminders[0].type, '1_MONTH');
assert.match(remSkipped.reminders[0].message, /through Jun 12, 2027/);
assert.strictEqual(sb._sheets['Packages'].rows[2][18], 'Skipped', '2-Mo column marked Skipped');

// PKG-003 with 0 remaining gets NO reminder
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
const remZero = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-15T18:00:00Z'));
assert.strictEqual(remZero.count, 0, 'Completed package does not receive expiration reminder');

// 19. Verify doPost JSON entrypoint works
const postResRaw = sb.doPost({
  postData: { contents: JSON.stringify({ token, cmd: 'balance|PKG-001|0' }) }
});
const postRes = JSON.parse(postResRaw.getContent());
assert.strictEqual(postRes.ok, 'yes');
assert.match(postRes.message, /current massage package balance/);

// 20. Verify re-running setupSpreadsheet() does NOT wipe token or data
sb.setupSpreadsheet();
assert.strictEqual(sb._sheets['Settings'].rows[1][1], token, 'Token preserved on re-setup');
assert.strictEqual(sb._sheets['Packages'].rows[1][1], 'Sarah', 'Existing client data preserved on re-setup');

console.log('ALL 20 TESTS PASSED!');
console.log('\n--- Sample Welcome SMS ---\n' + welcomeRes.message);
console.log('\n--- Sample Visit SMS ---\n' + log1.message);
console.log('\n--- Sample 2-Month Reminder SMS ---\n' + rem2m.reminders[0].message);
console.log('\n--- Sample 1-Month Reminder SMS ---\n' + rem1m.reminders[0].message);
console.log('\n--- Sample Undo SMS ---\n' + undoRes.message);
