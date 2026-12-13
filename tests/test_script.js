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

// 1. Setup creates 3 sheets, pre-configures Olga (8+8+4), removes Sheet1
sb.setupSpreadsheet();
assert.ok(sb._sheets['Settings'], 'Settings sheet created');
assert.ok(sb._sheets['Packages'], 'Packages sheet created');
assert.ok(sb._sheets['Visit Log'], 'Visit Log sheet created');
assert.ok(!sb._sheets['Sheet1'], 'Default empty Sheet1 removed');
assert.strictEqual(sb._sheets['Packages'].rows[1][1], 'Olga', 'Default client is Olga');

const token = sb._sheets['Settings'].rows[1][1];
assert.strictEqual(token.length, 24, 'Token generated');
sb._sheets['Settings'].rows[2][1] = 'Elena';
sb._sheets['Settings'].rows[7][1] = 'elena@example.com';

sb._sheets['Packages'].rows[1][2] = '(310) 555-0199';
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

// 4. Menu ordering & no Undo before first visit
const t0 = new Date('2026-12-12T22:15:00Z');
const menu0 = sb.handleRequest_({ token, action: 'menu' }, t0);
assert.strictEqual(menu0.ok, 'yes');
assert.deepStrictEqual(Array.from(menu0.items), [
  'Log: Her Body Massage (8/8 left)',
  'Log: His Body Massage (8/8 left)',
  'Log: Facial Massage (4/4 left)',
  'Send Balance Summary',
  'Send Welcome & 6-Mo Terms'
]);

// 5. Welcome SMS for Olga
const welcomeRes = sb.handleRequest_({ token, cmd: menu0.map['Send Welcome & 6-Mo Terms'] }, t0);
assert.strictEqual(welcomeRes.ok, 'yes');
assert.strictEqual(welcomeRes.send_sms, 'yes');
assert.strictEqual(welcomeRes.phone, '+13105550199');
assert.match(welcomeRes.message, /Hi Olga! Welcome to your Massage Package\./);
assert.match(welcomeRes.message, /Valid through: Jun 12, 2027 \(6 months\)/);

// 6. Log His Body Massage #1 of 8 -> SMS goes ONLY to Olga
const log1 = sb.handleRequest_({ token, cmd: 'log|PKG-001|2' }, new Date('2026-12-12T22:20:00Z'));
assert.strictEqual(log1.ok, 'yes');
assert.strictEqual(log1.phone, '+13105550199');
assert.match(log1.message, /Hi Olga!/);
assert.match(log1.message, /Session recorded: His Body Massage \(#1 of 8\)/);
assert.match(log1.message, /His Body Massage: 7 of 8 left/);

// 7. Duplicate tap on SAME slot within 3 min -> BLOCKED
const dup = sb.handleRequest_({ token, cmd: 'log|PKG-001|2' }, new Date('2026-12-12T22:21:00Z'));
assert.strictEqual(dup.ok, 'no');
assert.match(dup.alert, /Duplicate blocked/);

// 8. Different slots 1 min later -> ALLOWED
const log2 = sb.handleRequest_({ token, cmd: 'log|PKG-001|1' }, new Date('2026-12-12T22:21:00Z'));
assert.strictEqual(log2.ok, 'yes');
const log3 = sb.handleRequest_({ token, cmd: 'log|PKG-001|3' }, new Date('2026-12-12T22:21:30Z'));
assert.strictEqual(log3.ok, 'yes');

// 9. Contextual Undo appears
const menu1 = sb.handleRequest_({ token, action: 'menu' }, new Date('2026-12-12T22:25:00Z'));
assert.ok(menu1.items.some(x => x.includes('Undo Last (#004: Facial Massage)')));

// 10. Undo voids #004 and restores Facial back to 4 of 4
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

// 12. Reminders before 2-month mark -> 0
const remEarly = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-11T18:00:00Z'));
assert.strictEqual(remEarly.count, 0);

// 13. Exactly 2 months before expiry -> 2_MONTHS reminder
const rem2m = sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-12T18:00:00Z'));
assert.strictEqual(rem2m.count, 1);
assert.strictEqual(rem2m.reminders[0].type, '2_MONTHS');
assert.match(rem2m.reminders[0].message, /Hi Olga! Friendly reminder that your massage package is valid for 2 more months/);
assert.ok(!rem2m.reminders[0].message.includes('Facial Massage'), 'Completed Facial omitted');

// 14. Next day -> NOT sent again
assert.strictEqual(sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-04-13T18:00:00Z')).count, 0);

// 15. Exactly 1 month before expiry -> 1_MONTH reminder via mobile panel send_due_reminder
const rem1mBtn = sb.handleRequest_({ token, cmd: 'send_due_reminder|PKG-001|0' }, new Date('2027-05-12T18:00:00Z'));
assert.strictEqual(rem1mBtn.ok, 'yes');
assert.strictEqual(rem1mBtn.send_sms, 'yes');
assert.match(rem1mBtn.message, /1 month remains on your massage package/);

// 16. Next day -> NOT sent again
assert.strictEqual(sb.handleRequest_({ token, action: 'reminders' }, new Date('2027-05-13T18:00:00Z')).count, 0);

// 17. Expired package -> logging blocked
const afterExp = sb.handleRequest_({ token, cmd: 'log|PKG-001|1' }, new Date('2027-06-13T18:00:00Z'));
assert.strictEqual(afterExp.ok, 'no');
assert.match(afterExp.alert, /Package expired on Jun 12, 2027/);

// 18. Skipped 2-month window with Date object in EXP_DATE + completed package gets no reminder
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

// 19. doPost JSON entrypoint
const postRes = JSON.parse(sb.doPost({
  postData: { contents: JSON.stringify({ token, cmd: 'balance|PKG-001|0' }) }
}).getContent());
assert.strictEqual(postRes.ok, 'yes');

// 20. Mobile Web Panel HTML render + embedded JS syntax check + webGetState
const htmlOut = sb.doGet({ parameter: { token } }).getContent();
assert.match(htmlOut, /Massage Package Tracker/);
const scriptMatch = htmlOut.match(/<script>([\s\S]*?)<\/script>/);
assert.ok(scriptMatch, 'Mobile panel includes inline script');
new Function(scriptMatch[1]); // Throws if any syntax error inside mobile HTML JS!

const stateOk = sb.webGetState(token);
assert.strictEqual(stateOk.ok, 'yes');
assert.strictEqual(stateOk.packages[0].client, 'Olga');
assert.ok(stateOk.recentLogs.length > 0, 'Recent logs populated');
assert.strictEqual(sb.webGetState('bad-token').ok, 'no');

// 21. Re-running setupSpreadsheet() preserves token and data
sb.setupSpreadsheet();
assert.strictEqual(sb._sheets['Settings'].rows[1][1], token);
assert.strictEqual(sb._sheets['Packages'].rows[1][1], 'Olga');

console.log('ALL 21 TESTS PASSED!');
