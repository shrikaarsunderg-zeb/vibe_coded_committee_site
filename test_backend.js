/**
 * Local unit & integration test harness for Code.gs.
 * Mocks Google Apps Script globals with real SHA-256 hashing and an in-memory Sheet.
 * Run: node test_backend.js
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const assert = require('assert');

// --- In-memory Google Apps Script fakes ---
class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.numRows = numRows;
    this.numCols = numCols;
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowData = this.sheet.data[this.row - 1 + r] || [];
      const slice = [];
      for (let c = 0; c < this.numCols; c++) {
        slice.push(rowData[this.col - 1 + c] === undefined ? '' : rowData[this.col - 1 + c]);
      }
      out.push(slice);
    }
    return out;
  }
  setValues(values) {
    for (let r = 0; r < values.length; r++) {
      const ri = this.row - 1 + r;
      if (!this.sheet.data[ri]) this.sheet.data[ri] = [];
      for (let c = 0; c < values[r].length; c++) {
        this.sheet.data[ri][this.col - 1 + c] = values[r][c];
      }
    }
    return this;
  }
  setFontWeight() { return this; }
}

class FakeSheet {
  constructor(name) {
    this.name = name;
    this.data = [];
    this.frozenRows = 0;
  }
  getLastRow() {
    return this.data.length;
  }
  getLastColumn() {
    return this.data.reduce((m, r) => Math.max(m, r ? r.length : 0), 0);
  }
  getRange(row, col, numRows = 1, numCols = 1) {
    return new FakeRange(this, row, col, numRows, numCols);
  }
  setFrozenRows(n) { this.frozenRows = n; }
  deleteRow(rowIndex) {
    this.data.splice(rowIndex - 1, 1);
  }
}

class FakeSpreadsheet {
  constructor() {
    this.sheets = new Map();
    this.tz = 'Asia/Kolkata';
  }
  getSheetByName(name) { return this.sheets.get(name) || null; }
  insertSheet(name) {
    const s = new FakeSheet(name);
    this.sheets.set(name, s);
    return s;
  }
  getSpreadsheetTimeZone() { return this.tz; }
}

function createHarness() {
  const ss = new FakeSpreadsheet();
  const scriptProps = new Map();
  const logs = [];
  const sentEmails = [];
  const triggers = [];
  let nextFetchHandler = null;

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      openById: () => ss
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (scriptProps.has(k) ? scriptProps.get(k) : null),
        setProperty: (k, v) => { scriptProps.set(k, String(v)); },
        deleteProperty: (k) => { scriptProps.delete(k); },
        getProperties: () => Object.fromEntries(scriptProps.entries())
      })
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {}
      })
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA-256' },
      Charset: { UTF_8: 'UTF-8' },
      computeDigest: (_alg, input) => {
        const buf = crypto.createHash('sha256').update(String(input), 'utf8').digest();
        return Array.from(buf).map((b) => (b > 127 ? b - 256 : b));
      },
      getUuid: () => crypto.randomUUID(),
      formatDate: (date) => {
        // Fixed deterministic IST-offset helper for testing
        const ist = new Date(date.getTime() + 5.5 * 3600 * 1000);
        return ist.toISOString().slice(0, 10);
      }
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (text) => ({
        _text: text,
        setMimeType() { return this; },
        getContent() { return this._text; }
      })
    },
    Logger: {
      log: (msg) => logs.push(String(msg))
    },
    UrlFetchApp: {
      fetch: (url, opts) => {
        if (!nextFetchHandler) throw new Error('No mock fetch handler set');
        return nextFetchHandler(url, opts);
      }
    },
    MailApp: {
      sendEmail: (to, subject, body) => {
        sentEmails.push({ to, subject, body });
      }
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => 'mentor@college.edu' })
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => {
        const idx = triggers.indexOf(t);
        if (idx !== -1) triggers.splice(idx, 1);
      },
      newTrigger: (fnName) => ({
        timeBased() { return this; },
        everyDays() { return this; },
        atHour() { return this; },
        create() {
          const t = { getHandlerFunction: () => fnName };
          triggers.push(t);
          return t;
        }
      })
    }
  };

  vm.createContext(sandbox);
  const code = fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8');
  vm.runInContext(code, sandbox, { filename: 'Code.gs' });

  function post(body) {
    const out = sandbox.doPost({
      postData: { contents: JSON.stringify(body) }
    });
    return JSON.parse(out.getContent());
  }

  function get(params) {
    const out = sandbox.doGet({ parameter: params });
    return JSON.parse(out.getContent());
  }

  function mockGroq(responseCode, content, fullBodyOverride) {
    nextFetchHandler = (url, opts) => {
      assert.strictEqual(url, 'https://api.groq.com/openai/v1/chat/completions');
      const reqPayload = JSON.parse(opts.payload);
      assert.ok(opts.headers.Authorization.startsWith('Bearer '));
      assert.strictEqual(reqPayload.model, 'openai/gpt-oss-120b');
      const body = fullBodyOverride !== undefined
        ? fullBodyOverride
        : JSON.stringify({ choices: [{ message: { content } }] });
      return {
        getResponseCode: () => responseCode,
        getContentText: () => body
      };
    };
  }

  return { sandbox, ss, scriptProps, logs, sentEmails, triggers, post, get, mockGroq };
}

function runTests() {
  const h = createHarness();
  let passed = 0;
  function test(name, fn) {
    fn();
    passed++;
    console.log('  PASS  ' + name);
  }

  // 1. Setup Sheet tabs & headers
  test('setupSheet creates all 8 tabs with exact headers (idempotent)', () => {
    h.sandbox.setupSheet();
    h.sandbox.setupSheet();
    const expected = {
      Accounts: ['username', 'display_name', 'role', 'squad', 'password_hash', 'created_at'],
      Members: ['name', 'squad', 'role_in_squad', 'name_variants'],
      Meetings: ['id', 'date', 'time', 'title', 'source_notes_id', 'created_at'],
      Tasks: ['id', 'squad', 'title', 'owner', 'status', 'deadline', 'question_flag', 'source_sentence', 'source_notes_id', 'handover_note', 'created_by', 'created_at', 'updated_at'],
      Announcements: ['id', 'title', 'body', 'date', 'pinned', 'squad'],
      Events: ['id', 'name', 'date', 'squad', 'notes'],
      Notes: ['id', 'uploaded_by', 'uploaded_at', 'raw_text', 'parsed_json', 'status'],
      Log: ['timestamp', 'user', 'action', 'detail']
    };
    for (const [tab, headers] of Object.entries(expected)) {
      const sheet = h.ss.getSheetByName(tab);
      assert.ok(sheet, `Missing tab ${tab}`);
      assert.deepStrictEqual(sheet.data[0], headers, `Header mismatch on ${tab}`);
      assert.strictEqual(sheet.frozenRows, 1);
    }
  });

  // 2. Seed refuses placeholder passwords & hashes real test passwords without logging plain text
  const testPasswords = {
    sm_squad: 'Test-SM-Pass-1!',
    acad_squad: 'Test-Acad-Pass-2!',
    sports_squad: 'Test-Sports-Pass-3!',
    cr_squad: 'Test-CR-Pass-4!',
    cultural_squad: 'Test-Cult-Pass-5!',
    mentor: 'Test-Mentor-Pass-6!'
  };

  test('seedAccounts refuses placeholders before replacement', () => {
    assert.throws(() => h.sandbox.seedAccounts(), /placeholders/i);
  });

  test('seedAccounts writes SHA-256 hashes only and logs "Seed complete" only', () => {
    vm.runInContext(
      'SEED_ACCOUNTS = ' + JSON.stringify([
        { username: 'sm_squad', display_name: 'Social Media Squad', role: 'member', squad: 'Social Media', password: testPasswords.sm_squad },
        { username: 'acad_squad', display_name: 'Academic Squad', role: 'member', squad: 'Academic', password: testPasswords.acad_squad },
        { username: 'sports_squad', display_name: 'Sports Squad', role: 'member', squad: 'Sports', password: testPasswords.sports_squad },
        { username: 'cr_squad', display_name: 'CR Squad', role: 'member', squad: 'CR', password: testPasswords.cr_squad },
        { username: 'cultural_squad', display_name: 'Cultural Squad', role: 'member', squad: 'Cultural', password: testPasswords.cultural_squad },
        { username: 'mentor', display_name: 'Committee Mentor', role: 'mentor', squad: 'ALL', password: testPasswords.mentor }
      ]),
      h.sandbox
    );
    h.logs.length = 0;
    const res = h.sandbox.seedAccounts();
    assert.strictEqual(res, 'Seed complete');
    assert.deepStrictEqual(h.logs, ['Seed complete']);

    const acctRows = h.ss.getSheetByName('Accounts').data.slice(1);
    assert.strictEqual(acctRows.length, 6);
    for (const row of acctRows) {
      const [uname, , , , hash] = row;
      const expectedHash = crypto.createHash('sha256').update(testPasswords[uname]).digest('hex');
      assert.strictEqual(hash, expectedHash);
      assert.ok(!row.includes(testPasswords[uname]), 'Plain-text password leaked into sheet!');
    }
    // Re-running is idempotent
    h.sandbox.seedAccounts();
    assert.strictEqual(h.ss.getSheetByName('Accounts').data.slice(1).length, 6);
  });

  // Seed sample members for parser & dropdown tests
  h.ss.getSheetByName('Members').data.push(
    ['Aarav Mehta', 'Academic', 'Lead', 'Aarav, Aaru, AM'],
    ['Ananya Iyer', 'Social Media', 'Lead', 'Ananya, Anu'],
    ['Kabir Nair', 'Sports', 'Lead', 'Kabir, Kab'],
    ['Rohan Verma', 'CR', 'Class Rep', 'Rohan, Ro'],
    ['Meera Joshi', 'Cultural', 'Lead', 'Meera, MJ']
  );

  // 3. Health check & Login / Auth rules
  test('doGet ping returns ok JSON', () => {
    const res = h.get({ action: 'ping' });
    assert.strictEqual(res.ok, true);
    assert.strictEqual(res.service, 'committee-hub-api');
  });

  let acadToken, smToken, mentorToken;
  test('login fails with one identical generic error for wrong user, squad, or password', () => {
    const expected = 'Check your username, squad, and password';
    const r1 = h.post({ action: 'login', username: 'unknown', squad: 'Academic', password: testPasswords.acad_squad });
    const r2 = h.post({ action: 'login', username: 'acad_squad', squad: 'Sports', password: testPasswords.acad_squad });
    const r3 = h.post({ action: 'login', username: 'acad_squad', squad: 'Academic', password: 'wrong' });
    assert.strictEqual(r1.ok, false);
    assert.strictEqual(r1.error, expected);
    assert.strictEqual(r2.error, expected);
    assert.strictEqual(r3.error, expected);
  });

  test('login succeeds with 12-hour token and verifySession works', () => {
    const rAcad = h.post({ action: 'login', username: 'acad_squad', squad: 'Academic', password: testPasswords.acad_squad });
    assert.strictEqual(rAcad.ok, true);
    assert.strictEqual(rAcad.user.squad, 'Academic');
    assert.strictEqual(rAcad.user.role, 'member');
    const ttlHours = (rAcad.expiresAt - Date.now()) / (1000 * 60 * 60);
    assert.ok(ttlHours > 11.9 && ttlHours <= 12.01, `Unexpected TTL hours: ${ttlHours}`);
    acadToken = rAcad.token;

    const rSm = h.post({ action: 'login', username: 'sm_squad', squad: 'Social Media', password: testPasswords.sm_squad });
    smToken = rSm.token;

    const rMentor = h.post({ action: 'login', username: 'mentor', squad: 'ALL', password: testPasswords.mentor });
    assert.strictEqual(rMentor.user.role, 'mentor');
    mentorToken = rMentor.token;

    const ver = h.post({ action: 'verifySession', token: acadToken });
    assert.strictEqual(ver.ok, true);
    assert.strictEqual(ver.user.username, 'acad_squad');
  });

  test('expired session token is rejected', () => {
    const rTmp = h.post({ action: 'login', username: 'cr_squad', squad: 'CR', password: testPasswords.cr_squad });
    const key = 'SESSION_' + rTmp.token;
    const stored = JSON.parse(h.scriptProps.get(key));
    stored.expiresAt = Date.now() - 1000;
    h.scriptProps.set(key, JSON.stringify(stored));
    const ver = h.post({ action: 'verifySession', token: rTmp.token });
    assert.strictEqual(ver.ok, false);
    assert.strictEqual(ver.status, 401);
  });

  // 4. Access control enforcement
  let acadTaskId, smTaskId;
  test('squad can raise task for own squad, blocked from raising for another squad', () => {
    const ok = h.post({
      action: 'createTask',
      token: acadToken,
      title: 'Draft hackathon syllabus',
      owner: 'Aarav Mehta',
      deadline: '2026-12-28'
    });
    assert.strictEqual(ok.ok, true);
    assert.strictEqual(ok.task.squad, 'Academic');
    acadTaskId = ok.task.id;

    const cross = h.post({
      action: 'createTask',
      token: acadToken,
      squad: 'Sports',
      title: 'Sneaky cross-squad task'
    });
    assert.strictEqual(cross.ok, false);
    assert.strictEqual(cross.status, 403);

    const smOk = h.post({
      action: 'createTask',
      token: smToken,
      title: 'Post launch reel',
      owner: 'Ananya Iyer',
      deadline: '2026-12-29'
    });
    smTaskId = smOk.task.id;
  });

  test('squad sees only its own tasks and members; mentor sees all', () => {
    const acadDash = h.post({ action: 'getDashboard', token: acadToken });
    assert.strictEqual(acadDash.tasks.length, 1);
    assert.strictEqual(acadDash.tasks[0].squad, 'Academic');
    assert.strictEqual(acadDash.members.length, 1);
    assert.strictEqual(acadDash.squadSummary, undefined);

    const mentorDash = h.post({ action: 'getDashboard', token: mentorToken });
    assert.strictEqual(mentorDash.tasks.length, 2);
    assert.strictEqual(mentorDash.members.length, 5);
    assert.strictEqual(mentorDash.squadSummary.length, 5);
  });

  test('squad can edit status & handover_note on own task, blocked from other fields/squads/delete', () => {
    const ok = h.post({
      action: 'updateTask',
      token: acadToken,
      id: acadTaskId,
      status: 'In progress',
      handover_note: 'Waiting on faculty approval'
    });
    assert.strictEqual(ok.ok, true);
    assert.strictEqual(ok.task.status, 'In progress');
    assert.strictEqual(ok.task.handover_note, 'Waiting on faculty approval');

    const editTitle = h.post({ action: 'updateTask', token: acadToken, id: acadTaskId, title: 'Renamed' });
    assert.strictEqual(editTitle.status, 403);

    const editOther = h.post({ action: 'updateTask', token: acadToken, id: smTaskId, status: 'Done' });
    assert.strictEqual(editOther.status, 403);

    const del = h.post({ action: 'deleteTask', token: acadToken, id: acadTaskId });
    assert.strictEqual(del.status, 403);
  });

  test('squad blocked from Notes, Mentor view, and Logs; attendance check-in allowed for own squad', () => {
    assert.strictEqual(h.post({ action: 'listNotes', token: acadToken }).status, 403);
    assert.strictEqual(h.post({ action: 'getMentorView', token: acadToken }).status, 403);
    assert.strictEqual(h.post({ action: 'listLogs', token: acadToken }).status, 403);
    assert.strictEqual(h.post({ action: 'analyseNotes', token: acadToken, rawText: 'hi' }).status, 403);

    const attOk = h.post({ action: 'markAttendance', token: acadToken, squad: 'Academic', present: true });
    assert.strictEqual(attOk.ok, true);
    const attBad = h.post({ action: 'markAttendance', token: acadToken, squad: 'Cultural', present: true });
    assert.strictEqual(attBad.status, 403);
  });

  // 5. Groq parser tests on ALL 5 sample notes + edge cases
  h.scriptProps.set('GROQ_API_KEY', 'gsk_test_placeholder_not_real');

  test('parser handles missing/invalid JSON safely without saving anything', () => {
    const notesBefore = h.ss.getSheetByName('Notes').data.length;
    h.mockGroq(200, 'Sorry, here are the notes: not valid json');
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: 'hello' });
    assert.strictEqual(res.ok, false);
    assert.ok(res.rawOutput.includes('not valid json'));
    assert.strictEqual(h.ss.getSheetByName('Notes').data.length, notesBefore);
  });

  test('parser handles HTTP 429 rate limit cleanly', () => {
    h.mockGroq(429, '');
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: 'hello' });
    assert.strictEqual(res.ok, false);
    assert.match(res.error, /rate limit/i);
  });

  test('Sample Note 1 (general sync) strips ```json fences and groups by squad', () => {
    const raw = fs.readFileSync(path.join(__dirname, 'sample-notes/01-general-committee-sync.txt'), 'utf8');
    const fenced = '```json\n' + JSON.stringify({
      meeting_date: '2026-12-28',
      meeting_date_ambiguous: false,
      meeting_date_raw: '2026-12-28',
      meeting_time: '18:00',
      meeting_title: 'Weekly Committee Sync',
      announcements: [{ title: 'Winter Fest registration closes', body: 'Closes on 2027-01-10 for all squads.', date: '2026-12-28', pinned: true, squad: 'ALL' }],
      events: [
        { name: 'Cultural Diwali Night planning kick-off', date: '2027-01-15', squad: 'Cultural', notes: 'venue confirmation pending' },
        { name: 'Inter-Squad Cricket Tournament', date: '2027-01-22', squad: 'Sports', notes: 'main ground booked' }
      ],
      tasks: [
        { squad: 'ACADS', title: 'Finalize hackathon problem statements', owner_name: 'Aarav', deadline: '2027-01-03', question_flag: false, source_sentence: 'ACADS: Aarav will finalize the hackathon problem statements by 2027-01-03.' },
        { squad: 'Cultural', title: 'Book auditorium lighting rig for Diwali Night', owner_name: 'Meera', deadline: '2027-01-08', question_flag: false, source_sentence: 'Cultural: Meera needs to book the auditorium lighting rig for Diwali Night by 2027-01-08.' },
        { squad: 'CR', title: 'Complete hostel monitoring roster', owner_name: 'Rohan', deadline: '2027-01-02', question_flag: false, source_sentence: 'CR: Rohan must complete the hostel monitoring roster before 2027-01-02.' },
        { squad: 'Social Media', title: 'Publish teaser reel on Instagram', owner_name: 'Ananya', deadline: '2027-01-04', question_flag: false, source_sentence: 'Social Media: Ananya will publish the teaser reel on Instagram by 2027-01-04.' },
        { squad: 'Sports', title: 'Confirm match umpires and scoreboard volunteers', owner_name: 'Kabir', deadline: '2027-01-12', question_flag: false, source_sentence: 'Sports: Kabir will confirm match umpires and scoreboard volunteers by 2027-01-12.' }
      ]
    }) + '\n```';
    h.mockGroq(200, fenced);
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: raw, uploadDate: '2026-12-27' });
    assert.strictEqual(res.ok, true);
    assert.strictEqual(res.needsDateConfirmation, false);
    assert.strictEqual(res.tasks.length, 5);
    assert.strictEqual(res.unassigned.length, 0);
    assert.strictEqual(res.groupedBySquad.Academic[0].owner, 'Aarav Mehta');
    assert.strictEqual(res.events.length, 2);
    assert.strictEqual(res.announcements[0].pinned, true);

    // Apply writes to Meetings, Tasks, Announcements, Events, Notes(applied), and Log
    const applied = h.post({
      action: 'applyNotes',
      token: mentorToken,
      rawText: raw,
      meeting: res.meeting,
      tasks: res.tasks,
      announcements: res.announcements,
      events: res.events
    });
    assert.strictEqual(applied.ok, true);
    assert.strictEqual(applied.counts.tasks, 5);
    assert.strictEqual(h.ss.getSheetByName('Notes').data[1][5], 'applied');
  });

  test('Sample Note 2 (relative dates) resolves relative dates & matches name_variants', () => {
    const raw = fs.readFileSync(path.join(__dirname, 'sample-notes/02-relative-date.txt'), 'utf8');
    // Reference: 2026-12-27 (Sunday)
    h.mockGroq(200, JSON.stringify({
      meeting_date: '2026-12-27',
      meeting_date_ambiguous: false,
      meeting_time: '19:30',
      meeting_title: 'Quick Standup',
      announcements: [{ title: 'Update handover notes', body: 'All squads before next Monday.', date: '2026-12-27', pinned: false, squad: 'ALL' }],
      events: [],
      tasks: [
        { squad: 'ACADS', title: 'Share hackathon judging rubric', owner_name: 'Aaru', deadline: 'next Friday', question_flag: false, source_sentence: 'ACADS: Aaru to share the hackathon judging rubric by next Friday.' },
        { squad: 'Social Media', title: 'Post event countdown story', owner_name: 'Ananya', deadline: 'tomorrow', question_flag: false, source_sentence: 'Social Media: Ananya will post the event countdown story tomorrow.' },
        { squad: 'CR', title: 'Send hostel attendance check-in summary', owner_name: 'Rohan', deadline: 'in 3 days', question_flag: false, source_sentence: 'CR: Rohan should send the hostel attendance check-in summary in 3 days.' },
        { squad: 'Cultural', title: 'Confirm Holi color stall budget', owner_name: '', deadline: 'this Wednesday', question_flag: true, source_sentence: 'Cultural: Confirm whether the Holi color stall budget is approved by this Wednesday.' }
      ]
    }));
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: raw, uploadDate: '2026-12-27' });
    assert.strictEqual(res.ok, true);
    assert.strictEqual(res.groupedBySquad.Academic[0].owner, 'Aarav Mehta');
    assert.strictEqual(res.groupedBySquad.Academic[0].deadline, '2027-01-08');
    assert.strictEqual(res.groupedBySquad['Social Media'][0].deadline, '2026-12-28');
    assert.strictEqual(res.groupedBySquad.CR[0].deadline, '2026-12-30');
    assert.strictEqual(res.groupedBySquad.Cultural[0].deadline, '2026-12-30');
    assert.strictEqual(res.groupedBySquad.Cultural[0].question_flag, true);
  });

  test('Sample Note 3 (ambiguous date) triggers Confirm date and saves nothing', () => {
    const raw = fs.readFileSync(path.join(__dirname, 'sample-notes/03-ambiguous-date.txt'), 'utf8');
    const tasksBefore = h.ss.getSheetByName('Tasks').data.length;
    const notesBefore = h.ss.getSheetByName('Notes').data.length;
    h.mockGroq(200, '<think>Date 05/06 could be May 6 or June 5.</think>' + JSON.stringify({
      meeting_date: null,
      meeting_date_ambiguous: true,
      meeting_date_raw: '05/06 (sometime next week, evening)',
      meeting_time: null,
      meeting_title: 'Mid-Month Catchup',
      announcements: [],
      events: [],
      tasks: [
        { squad: 'Academic', title: 'Check Lab 3 availability', owner_name: 'Aarav', deadline: null, question_flag: true, source_sentence: 'Academic squad: Aarav will check if Lab 3 is free for the coding workshop.' }
      ]
    }));
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: raw, uploadDate: '2026-12-27' });
    assert.strictEqual(res.ok, true);
    assert.strictEqual(res.needsDateConfirmation, true);
    assert.strictEqual(res.meeting.date_raw, '05/06 (sometime next week, evening)');
    assert.strictEqual(h.ss.getSheetByName('Tasks').data.length, tasksBefore);
    assert.strictEqual(h.ss.getSheetByName('Notes').data.length, notesBefore);

    // applyNotes also refuses unconfirmed date
    const refused = h.post({ action: 'applyNotes', token: mentorToken, rawText: raw, meeting: res.meeting, tasks: res.tasks });
    assert.strictEqual(refused.ok, false);
    assert.strictEqual(refused.needsDateConfirmation, true);
    assert.strictEqual(h.ss.getSheetByName('Tasks').data.length, tasksBefore);
  });

  test('Sample Note 4 (unmatched names) routes unknown owners to Unassigned queue', () => {
    const raw = fs.readFileSync(path.join(__dirname, 'sample-notes/04-unmatched-name.txt'), 'utf8');
    h.mockGroq(200, JSON.stringify({
      meeting_date: '2026-12-29',
      meeting_date_ambiguous: false,
      meeting_time: '20:00',
      meeting_title: 'Emergency Prep Call',
      announcements: [],
      events: [],
      tasks: [
        { squad: 'Social Media', title: 'Design registration banner', owner_name: 'Priya Sharma', deadline: '2027-01-05', question_flag: false, source_sentence: 'Social Media: Design the registration banner with Priya Sharma by 2027-01-05.' },
        { squad: 'Academic', title: 'Coordinate faculty guest invitations', owner_name: 'Vikrant Rao', deadline: '2027-01-06', question_flag: false, source_sentence: 'Academic: Ask Vikrant Rao to coordinate faculty guest invitations by 2027-01-06.' },
        { squad: 'Sports', title: 'Submit equipment inventory sheet', owner_name: 'Kabir', deadline: '2027-01-04', question_flag: false, source_sentence: 'Sports: Kabir will submit the equipment inventory sheet by 2027-01-04.' }
      ]
    }));
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: raw, uploadDate: '2026-12-27' });
    assert.strictEqual(res.ok, true);
    assert.strictEqual(res.unassigned.length, 2);
    assert.deepStrictEqual(res.unassigned.map((u) => u.owner_raw), ['Priya Sharma', 'Vikrant Rao']);
    assert.strictEqual(res.groupedBySquad.Sports[0].owner, 'Kabir Nair');
  });

  test('Sample Note 5 (questions & handovers) preserves question_flag and name_variants', () => {
    const raw = fs.readFileSync(path.join(__dirname, 'sample-notes/05-questions-and-handovers.txt'), 'utf8');
    h.mockGroq(200, JSON.stringify({
      meeting_date: '2026-12-30',
      meeting_date_ambiguous: false,
      meeting_time: '17:15',
      meeting_title: 'Handover & Open Questions Review',
      announcements: [{ title: 'Hostel monitoring shift list live', body: 'Live on 2027-01-03.', date: '2027-01-03', pinned: false, squad: 'CR' }],
      events: [],
      tasks: [
        { squad: 'ACADS', title: 'Confirm hackathon team size limit (3 vs 4)', owner_name: 'Aaru', deadline: '2027-01-02', question_flag: true, source_sentence: 'ACADS: Should we extend the hackathon team size limit from 3 to 4? Needs mentor confirmation.' },
        { squad: 'CR', title: 'Check night-entry permission for volunteers', owner_name: 'Ro', deadline: '2027-01-03', question_flag: true, source_sentence: 'CR: Is night-entry permission required for the hostel monitoring volunteers during exam week?' },
        { squad: 'Cultural', title: 'Decide Holi pass pricing for members', owner_name: 'Meera', deadline: '2027-01-09', question_flag: true, source_sentence: 'Cultural: Should Holi passes be free for committee members or subsidized?' },
        { squad: 'Sports', title: 'Hand over referee contact list', owner_name: 'Kab', deadline: '2027-01-05', question_flag: false, source_sentence: 'Sports: Kabir will hand over the referee contact list in the handover notes by 2027-01-05.' }
      ]
    }));
    const res = h.post({ action: 'analyseNotes', token: mentorToken, rawText: raw, uploadDate: '2026-12-27' });
    assert.strictEqual(res.ok, true);
    assert.strictEqual(res.tasks.filter((t) => t.question_flag).length, 3);
    assert.strictEqual(res.groupedBySquad.CR[0].owner, 'Rohan Verma');
    assert.strictEqual(res.groupedBySquad.Sports[0].owner, 'Kabir Nair');
  });

  // 6. Calendar .ics, Daily Reminders, Quota Error, Logout
  test('getIcs generates valid RFC 5545 calendar invite and respects squad access', () => {
    const ok = h.post({ action: 'getIcs', token: acadToken, type: 'task', id: acadTaskId });
    assert.strictEqual(ok.ok, true);
    assert.ok(ok.ics.includes('BEGIN:VCALENDAR'));
    assert.ok(ok.ics.includes('DTSTART;VALUE=DATE:20261228'));

    const denied = h.post({ action: 'getIcs', token: acadToken, type: 'task', id: smTaskId });
    assert.strictEqual(denied.status, 404);
  });

  test('sendDailyReminders emails summary for tasks due in the next 2 days & trigger installs', () => {
    h.scriptProps.set('MEMBER_EMAILS_JSON', JSON.stringify({ 'Aarav Mehta': 'aarav@college.edu' }));
    h.sandbox.installDailyReminderTrigger();
    assert.strictEqual(h.triggers.length, 1);
    const out = h.sandbox.sendDailyReminders();
    assert.ok(out.sent >= 1);
    assert.ok(h.sentEmails.some((m) => m.to === 'aarav@college.edu'));
  });

  test('logout invalidates session token', () => {
    const res = h.post({ action: 'logout', token: smToken });
    assert.strictEqual(res.ok, true);
    const ver = h.post({ action: 'verifySession', token: smToken });
    assert.strictEqual(ver.status, 401);
  });

  test('quota errors return friendly message without stack trace', () => {
    const formatted = h.sandbox.handleError_(new Error('Service invoked too many times for one day: email.'));
    assert.strictEqual(formatted.status, 429);
    assert.ok(!formatted.error.includes('at '));
    assert.match(formatted.error, /daily limit/i);
  });

  console.log(`\nAll ${passed} backend test suites passed!`);
}

runTests();
