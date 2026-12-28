/**
 * Committee Hub — Google Apps Script Backend
 *
 * Sheet ID: 1H7FbwGMJrqcPS6g6Rw3YycN6CiViERL4kivT90knhJk
 *
 * Setup checklist:
 * 1. Run setupSheet() once to create the 8 tabs and Row-1 headers.
 * 2. In Project Settings -> Script Properties, add:
 *      GROQ_API_KEY = <your Groq API key>
 *    (Optional) GROQ_MODEL = openai/gpt-oss-120b
 *    (Optional) MEMBER_EMAILS_JSON = {"Member Name":"member@example.com"}
 * 3. Temporarily paste the 6 passwords into SEED_ACCOUNTS below, run
 *    seedAccounts() once (confirm it logs "Seed complete"), then IMMEDIATELY
 *    delete the SEED_ACCOUNTS constant from this script.
 * 4. Optionally run installDailyReminderTrigger() to enable daily emails.
 * 5. Deploy as Web App (Execute as: Me, Who has access: Anyone) and copy the
 *    web app URL into app.js.
 */

var SHEET_ID = '1H7FbwGMJrqcPS6g6Rw3YycN6CiViERL4kivT90knhJk';
var GROQ_ENDPOINT = 'https://api.groq.com/openai/v1/chat/completions';
// Note: llama-3.3-70b-versatile was deprecated June 17, 2026 and shut down
// August 16, 2026 on Groq's free/developer tier. Default to openai/gpt-oss-120b.
var DEFAULT_GROQ_MODEL = 'openai/gpt-oss-120b';

var SESSION_TTL_MS = 12 * 60 * 60 * 1000; // 12 hours
var SESSION_PREFIX = 'SESSION_';
var LOGIN_ERROR_MSG = 'Check your username, squad, and password';
var SQUADS = ['Social Media', 'Academic', 'Sports', 'CR', 'Cultural'];
var TASK_STATUSES = ['To do', 'In progress', 'Done'];

var TAB_SCHEMAS = {
  Accounts: ['username', 'display_name', 'role', 'squad', 'password_hash', 'created_at'],
  Members: ['name', 'squad', 'role_in_squad', 'name_variants'],
  Meetings: ['id', 'date', 'time', 'title', 'source_notes_id', 'created_at'],
  Tasks: [
    'id',
    'squad',
    'title',
    'owner',
    'status',
    'deadline',
    'question_flag',
    'source_sentence',
    'source_notes_id',
    'handover_note',
    'created_by',
    'created_at',
    'updated_at'
  ],
  Announcements: ['id', 'title', 'body', 'date', 'pinned', 'squad'],
  Events: ['id', 'name', 'date', 'squad', 'notes'],
  Notes: ['id', 'uploaded_by', 'uploaded_at', 'raw_text', 'parsed_json', 'status'],
  Log: ['timestamp', 'user', 'action', 'detail']
};

var SQUAD_ALIASES = {
  'social media': 'Social Media',
  'social': 'Social Media',
  'sm': 'Social Media',
  'sm_squad': 'Social Media',
  'academic': 'Academic',
  'academics': 'Academic',
  'acad': 'Academic',
  'acads': 'Academic',
  'acad_squad': 'Academic',
  'sports': 'Sports',
  'sport': 'Sports',
  'sports_squad': 'Sports',
  'cr': 'CR',
  'class rep': 'CR',
  'class representative': 'CR',
  'cr_squad': 'CR',
  'cultural': 'Cultural',
  'cult': 'Cultural',
  'cultural_squad': 'Cultural',
  'all': 'ALL',
  'all (mentor)': 'ALL',
  'mentor': 'ALL'
};

/**
 * TEMPORARY SEED CREDENTIALS
 * Replace each placeholder below right before running seedAccounts() once in
 * the Apps Script editor. NEVER commit real passwords to git. Delete this
 * entire constant immediately after seeing "Seed complete".
 */
var SEED_ACCOUNTS = [
  { username: 'sm_squad', display_name: 'Social Media Squad', role: 'member', squad: 'Social Media', password: '<PASTE_PASSWORD>' },
  { username: 'acad_squad', display_name: 'Academic Squad', role: 'member', squad: 'Academic', password: '<PASTE_PASSWORD>' },
  { username: 'sports_squad', display_name: 'Sports Squad', role: 'member', squad: 'Sports', password: '<PASTE_PASSWORD>' },
  { username: 'cr_squad', display_name: 'CR Squad', role: 'member', squad: 'CR', password: '<PASTE_PASSWORD>' },
  { username: 'cultural_squad', display_name: 'Cultural Squad', role: 'member', squad: 'Cultural', password: '<PASTE_PASSWORD>' },
  { username: 'mentor', display_name: 'Committee Mentor', role: 'mentor', squad: 'ALL', password: '<PASTE_PASSWORD>' }
];

// ============================================================================
// Setup & Seeding
// ============================================================================

/**
 * Creates all 8 required tabs with Row-1 headers (idempotent).
 */
function setupSheet() {
  var ss = getSpreadsheet_();
  var tabNames = Object.keys(TAB_SCHEMAS);
  for (var i = 0; i < tabNames.length; i++) {
    var name = tabNames[i];
    var headers = TAB_SCHEMAS[name];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    }
    var existing = sheet.getLastColumn() > 0
      ? sheet.getRange(1, 1, 1, headers.length).getValues()[0]
      : [];
    var hasAllHeaders = headers.every(function (h, idx) {
      return String(existing[idx] || '').trim() === h;
    });
    if (!hasAllHeaders) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  }
  return 'Setup complete';
}

/**
 * Seeds the 6 accounts with SHA-256 password hashes only.
 * Prints "Seed complete" only — never writes plain-text passwords to any cell or log.
 * Delete SEED_ACCOUNTS immediately after first successful run.
 */
function seedAccounts() {
  if (typeof SEED_ACCOUNTS === 'undefined' || !SEED_ACCOUNTS.length) {
    throw new Error('SEED_ACCOUNTS constant is missing. Restore it temporarily only if re-seeding.');
  }
  setupSheet();

  var existingRows = readTabObjects_('Accounts');
  var existingUsers = {};
  for (var i = 0; i < existingRows.length; i++) {
    existingUsers[String(existingRows[i].username).trim().toLowerCase()] = true;
  }

  var now = nowIso_();
  var toAppend = [];

  for (var j = 0; j < SEED_ACCOUNTS.length; j++) {
    var acct = SEED_ACCOUNTS[j];
    if (!acct.password || acct.password === '<PASTE_PASSWORD>') {
      throw new Error('Replace all <PASTE_PASSWORD> placeholders in SEED_ACCOUNTS before running seedAccounts().');
    }
    var uname = String(acct.username).trim().toLowerCase();
    if (existingUsers[uname]) {
      continue;
    }
    toAppend.push([
      acct.username,
      acct.display_name,
      acct.role,
      acct.squad,
      sha256Hex_(acct.password),
      now
    ]);
  }

  if (toAppend.length > 0) {
    appendRowsBatch_('Accounts', toAppend);
  }

  Logger.log('Seed complete');
  return 'Seed complete';
}

// ============================================================================
// Web App Entry Points
// ============================================================================

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    var action = String(params.action || 'ping').trim();
    if (action === 'ping') {
      return jsonResponse_({
        ok: true,
        service: 'committee-hub-api',
        timestamp: nowIso_()
      });
    }
    var result = dispatchAction_(action, params);
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_(handleError_(err));
  }
}

function doPost(e) {
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload;
    try {
      payload = JSON.parse(raw);
    } catch (parseErr) {
      return jsonResponse_({ ok: false, error: 'Invalid JSON request body.' });
    }
    var action = String(payload.action || '').trim();
    if (!action) {
      return jsonResponse_({ ok: false, error: 'Missing action parameter.' });
    }
    var result = dispatchAction_(action, payload);
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_(handleError_(err));
  }
}

function dispatchAction_(action, payload) {
  switch (action) {
    case 'login':
      return handleLogin_(payload);
    case 'logout':
      return handleLogout_(payload);
    case 'verifySession':
      return handleVerifySession_(payload);
    case 'getDashboard':
      return handleGetDashboard_(payload);
    case 'listTasks':
      return handleListTasks_(payload);
    case 'createTask':
      return handleCreateTask_(payload);
    case 'updateTask':
      return handleUpdateTask_(payload);
    case 'deleteTask':
      return handleDeleteTask_(payload);
    case 'listAnnouncements':
      return handleListAnnouncements_(payload);
    case 'createAnnouncement':
      return handleCreateAnnouncement_(payload);
    case 'updateAnnouncement':
      return handleUpdateAnnouncement_(payload);
    case 'deleteAnnouncement':
      return handleDeleteAnnouncement_(payload);
    case 'listMeetings':
      return handleListMeetings_(payload);
    case 'createMeeting':
      return handleCreateMeeting_(payload);
    case 'deleteMeeting':
      return handleDeleteMeeting_(payload);
    case 'listEvents':
      return handleListEvents_(payload);
    case 'createEvent':
      return handleCreateEvent_(payload);
    case 'deleteEvent':
      return handleDeleteEvent_(payload);
    case 'listMembers':
      return handleListMembers_(payload);
    case 'markAttendance':
      return handleMarkAttendance_(payload);
    case 'listNotes':
      return handleListNotes_(payload);
    case 'analyseNotes':
      return handleAnalyseNotes_(payload);
    case 'applyNotes':
      return handleApplyNotes_(payload);
    case 'getMentorView':
      return handleGetMentorView_(payload);
    case 'listLogs':
      return handleListLogs_(payload);
    case 'getIcs':
      return handleGetIcs_(payload);
    default:
      throw appError_('Unknown action: ' + action, 400);
  }
}

// ============================================================================
// Authentication & Access Control
// ============================================================================

function handleLogin_(payload) {
  var username = String(payload.username || '').trim();
  var squadInput = normalizeSquad_(payload.squad || '');
  var password = String(payload.password || '');

  if (!username || !squadInput || !password) {
    return { ok: false, error: LOGIN_ERROR_MSG };
  }

  var accounts = readTabObjects_('Accounts');
  var candidateHash = sha256Hex_(password);
  var matched = null;

  for (var i = 0; i < accounts.length; i++) {
    var row = accounts[i];
    var rowUser = String(row.username || '').trim();
    var rowSquad = normalizeSquad_(row.squad || '');
    var rowHash = String(row.password_hash || '').trim().toLowerCase();

    var userOk = safeEquals_(rowUser.toLowerCase(), username.toLowerCase());
    var squadOk = safeEquals_(rowSquad, squadInput);
    var passOk = safeEquals_(rowHash, candidateHash);

    if (userOk && squadOk && passOk) {
      matched = {
        username: rowUser,
        display_name: String(row.display_name || rowUser),
        role: String(row.role || 'member').trim().toLowerCase(),
        squad: rowSquad
      };
    }
  }

  if (!matched) {
    return { ok: false, error: LOGIN_ERROR_MSG };
  }

  pruneExpiredSessions_();

  var token = generateToken_();
  var expiresAt = Date.now() + SESSION_TTL_MS;
  var sessionObj = {
    username: matched.username,
    display_name: matched.display_name,
    role: matched.role,
    squad: matched.squad,
    expiresAt: expiresAt
  };

  PropertiesService.getScriptProperties().setProperty(
    SESSION_PREFIX + token,
    JSON.stringify(sessionObj)
  );

  appendLog_(matched.username, 'login', 'Signed in (' + matched.squad + ')');

  return {
    ok: true,
    token: token,
    expiresAt: expiresAt,
    user: matched
  };
}

function handleLogout_(payload) {
  var token = String(payload.token || '').trim();
  if (!token) {
    return { ok: true };
  }
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(SESSION_PREFIX + token);
  if (raw) {
    try {
      var session = JSON.parse(raw);
      appendLog_(session.username, 'logout', 'Signed out');
    } catch (e) {
      // Ignore malformed session entry on logout
    }
    props.deleteProperty(SESSION_PREFIX + token);
  }
  return { ok: true };
}

function handleVerifySession_(payload) {
  var user = requireAuth_(payload.token);
  return {
    ok: true,
    user: {
      username: user.username,
      display_name: user.display_name,
      role: user.role,
      squad: user.squad
    },
    expiresAt: user.expiresAt
  };
}

function requireAuth_(token) {
  var t = String(token || '').trim();
  if (!t) {
    throw appError_('Session expired. Please sign in again.', 401);
  }
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(SESSION_PREFIX + t);
  if (!raw) {
    throw appError_('Session expired. Please sign in again.', 401);
  }
  var session;
  try {
    session = JSON.parse(raw);
  } catch (e) {
    props.deleteProperty(SESSION_PREFIX + t);
    throw appError_('Session expired. Please sign in again.', 401);
  }
  if (!session.expiresAt || Date.now() > Number(session.expiresAt)) {
    props.deleteProperty(SESSION_PREFIX + t);
    throw appError_('Session expired. Please sign in again.', 401);
  }
  return session;
}

function requireMentor_(user) {
  if (user.role !== 'mentor') {
    throw appError_('Mentor access required.', 403);
  }
}

function pruneExpiredSessions_() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  var keys = Object.keys(all);
  var now = Date.now();
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (k.indexOf(SESSION_PREFIX) !== 0) continue;
    try {
      var data = JSON.parse(all[k]);
      if (!data.expiresAt || now > Number(data.expiresAt)) {
        props.deleteProperty(k);
      }
    } catch (e) {
      props.deleteProperty(k);
    }
  }
}

// ============================================================================
// Dashboard (batched read for 30s frontend cache)
// ============================================================================

function handleGetDashboard_(payload) {
  var user = requireAuth_(payload.token);
  var allTasks = readTabObjects_('Tasks');
  var allAnnouncements = readTabObjects_('Announcements');
  var allMeetings = readTabObjects_('Meetings');
  var allEvents = readTabObjects_('Events');
  var allMembers = readTabObjects_('Members');

  var tasks = scopeTasks_(allTasks, user);
  var announcements = scopeBySquadOrAll_(allAnnouncements, user);
  var events = scopeBySquadOrAll_(allEvents, user);
  var meetings = scopeMeetings_(allMeetings, tasks, user);
  var members = user.role === 'mentor'
    ? allMembers
    : allMembers.filter(function (m) {
        return normalizeSquad_(m.squad) === user.squad;
      });

  // Sort announcements: pinned first, then newest date
  announcements.sort(function (a, b) {
    var ap = toBool_(a.pinned) ? 1 : 0;
    var bp = toBool_(b.pinned) ? 1 : 0;
    if (ap !== bp) return bp - ap;
    return String(b.date || '').localeCompare(String(a.date || ''));
  });

  var response = {
    ok: true,
    user: {
      username: user.username,
      display_name: user.display_name,
      role: user.role,
      squad: user.squad
    },
    tasks: tasks,
    announcements: announcements,
    meetings: meetings,
    events: events,
    members: members
  };

  if (user.role === 'mentor') {
    var logs = readTabObjects_('Log');
    response.squadSummary = buildSquadSummary_(allTasks, logs);
    response.recentLogs = logs.slice(-50).reverse();
  }

  return response;
}

// ============================================================================
// Tasks CRUD
// ============================================================================

function handleListTasks_(payload) {
  var user = requireAuth_(payload.token);
  var tasks = scopeTasks_(readTabObjects_('Tasks'), user);
  return { ok: true, tasks: tasks };
}

function handleCreateTask_(payload) {
  var user = requireAuth_(payload.token);
  var title = String(payload.title || '').trim();
  if (!title) {
    throw appError_('Task title is required.', 400);
  }

  var squad;
  if (user.role === 'mentor') {
    squad = normalizeSquad_(payload.squad || '');
    if (SQUADS.indexOf(squad) === -1) {
      throw appError_('Please select a valid squad.', 400);
    }
  } else {
    if (payload.squad && normalizeSquad_(payload.squad) !== user.squad) {
      throw appError_('You can only raise tasks for your own squad.', 403);
    }
    squad = user.squad;
  }

  var status = normalizeStatus_(payload.status || 'To do');
  var owner = String(payload.owner || '').trim();
  var deadline = payload.deadline ? normalizeIsoDate_(payload.deadline) : '';
  if (payload.deadline && !deadline) {
    throw appError_('Deadline must be a valid date (YYYY-MM-DD).', 400);
  }

  var questionFlag = user.role === 'mentor' ? toBool_(payload.question_flag) : false;
  var sourceSentence = user.role === 'mentor' ? String(payload.source_sentence || '').trim() : '';
  var sourceNotesId = user.role === 'mentor' ? String(payload.source_notes_id || '').trim() : '';
  var handoverNote = String(payload.handover_note || '').trim();

  var now = nowIso_();
  var id = makeId_('TASK');
  var row = [
    id,
    squad,
    title,
    owner,
    status,
    deadline,
    questionFlag,
    sourceSentence,
    sourceNotesId,
    handoverNote,
    user.username,
    now,
    now
  ];

  appendRowsBatch_('Tasks', [row]);
  appendLog_(user.username, 'task_create', squad + ': ' + title + ' (' + id + ')');

  return { ok: true, task: rowToObject_('Tasks', row) };
}

function handleUpdateTask_(payload) {
  var user = requireAuth_(payload.token);
  var id = String(payload.id || '').trim();
  if (!id) {
    throw appError_('Task id is required.', 400);
  }

  var updates = payload.updates || payload;

  return withLock_(function () {
    var found = findRowById_('Tasks', id);
    if (!found) {
      throw appError_('Task not found.', 404);
    }

    var rowObj = found.object;
    if (user.role !== 'mentor' && normalizeSquad_(rowObj.squad) !== user.squad) {
      throw appError_('You can only edit tasks belonging to your own squad.', 403);
    }

    var mentorOnlyFields = ['title', 'owner', 'squad', 'deadline', 'question_flag', 'source_sentence', 'source_notes_id'];
    if (user.role !== 'mentor') {
      for (var i = 0; i < mentorOnlyFields.length; i++) {
        var f = mentorOnlyFields[i];
        if (Object.prototype.hasOwnProperty.call(updates, f) &&
            String(updates[f]) !== String(rowObj[f])) {
          throw appError_('Squad accounts may only update task status and handover note.', 403);
        }
      }
    }

    var changed = [];
    if (Object.prototype.hasOwnProperty.call(updates, 'status')) {
      var nextStatus = normalizeStatus_(updates.status);
      if (nextStatus !== rowObj.status) {
        rowObj.status = nextStatus;
        changed.push('status=' + nextStatus);
      }
    }
    if (Object.prototype.hasOwnProperty.call(updates, 'handover_note')) {
      var nextHandover = String(updates.handover_note || '').trim();
      if (nextHandover !== String(rowObj.handover_note || '')) {
        rowObj.handover_note = nextHandover;
        changed.push('handover_note');
      }
    }

    if (user.role === 'mentor') {
      if (Object.prototype.hasOwnProperty.call(updates, 'title')) {
        var nextTitle = String(updates.title || '').trim();
        if (!nextTitle) throw appError_('Task title cannot be empty.', 400);
        if (nextTitle !== rowObj.title) {
          rowObj.title = nextTitle;
          changed.push('title');
        }
      }
      if (Object.prototype.hasOwnProperty.call(updates, 'squad')) {
        var nextSquad = normalizeSquad_(updates.squad);
        if (SQUADS.indexOf(nextSquad) === -1) throw appError_('Invalid squad.', 400);
        if (nextSquad !== rowObj.squad) {
          rowObj.squad = nextSquad;
          changed.push('squad=' + nextSquad);
        }
      }
      if (Object.prototype.hasOwnProperty.call(updates, 'owner')) {
        var nextOwner = String(updates.owner || '').trim();
        if (nextOwner !== String(rowObj.owner || '')) {
          rowObj.owner = nextOwner;
          changed.push('owner=' + nextOwner);
        }
      }
      if (Object.prototype.hasOwnProperty.call(updates, 'deadline')) {
        var rawDeadline = updates.deadline;
        var nextDeadline = rawDeadline ? normalizeIsoDate_(rawDeadline) : '';
        if (rawDeadline && !nextDeadline) {
          throw appError_('Deadline must be a valid date (YYYY-MM-DD).', 400);
        }
        if (nextDeadline !== String(rowObj.deadline || '')) {
          rowObj.deadline = nextDeadline;
          changed.push('deadline=' + nextDeadline);
        }
      }
      if (Object.prototype.hasOwnProperty.call(updates, 'question_flag')) {
        var nextFlag = toBool_(updates.question_flag);
        if (nextFlag !== toBool_(rowObj.question_flag)) {
          rowObj.question_flag = nextFlag;
          changed.push('question_flag=' + nextFlag);
        }
      }
      if (Object.prototype.hasOwnProperty.call(updates, 'source_sentence')) {
        rowObj.source_sentence = String(updates.source_sentence || '').trim();
        changed.push('source_sentence');
      }
    }

    rowObj.updated_at = nowIso_();
    var sheet = getSpreadsheet_().getSheetByName('Tasks');
    var updatedRow = objectToRow_('Tasks', rowObj);
    sheet.getRange(found.rowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);

    appendLogUnlocked_(
      user.username,
      'task_update',
      id + ' (' + (changed.join(', ') || 'no change') + ')'
    );

    return { ok: true, task: rowObj };
  });
}

function handleDeleteTask_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var id = String(payload.id || '').trim();
  if (!id) throw appError_('Task id is required.', 400);

  return withLock_(function () {
    var deleted = deleteRowById_('Tasks', id);
    if (!deleted) throw appError_('Task not found.', 404);
    appendLogUnlocked_(user.username, 'task_delete', id + ': ' + deleted.title);
    return { ok: true, id: id };
  });
}

// ============================================================================
// Announcements, Meetings, Events, Members
// ============================================================================

function handleListAnnouncements_(payload) {
  var user = requireAuth_(payload.token);
  var list = scopeBySquadOrAll_(readTabObjects_('Announcements'), user);
  list.sort(function (a, b) {
    var ap = toBool_(a.pinned) ? 1 : 0;
    var bp = toBool_(b.pinned) ? 1 : 0;
    if (ap !== bp) return bp - ap;
    return String(b.date || '').localeCompare(String(a.date || ''));
  });
  return { ok: true, announcements: list };
}

function handleCreateAnnouncement_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var title = String(payload.title || '').trim();
  var body = String(payload.body || '').trim();
  if (!title) throw appError_('Announcement title is required.', 400);
  var date = payload.date ? normalizeIsoDate_(payload.date) : todayIso_();
  var pinned = toBool_(payload.pinned);
  var squad = normalizeSquad_(payload.squad || 'ALL') || 'ALL';
  if (squad !== 'ALL' && SQUADS.indexOf(squad) === -1) {
    throw appError_('Invalid squad for announcement.', 400);
  }
  var id = makeId_('ANN');
  var row = [id, title, body, date, pinned, squad];
  appendRowsBatch_('Announcements', [row]);
  appendLog_(user.username, 'announcement_create', id + ': ' + title);
  return { ok: true, announcement: rowToObject_('Announcements', row) };
}

function handleUpdateAnnouncement_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var id = String(payload.id || '').trim();
  var updates = payload.updates || payload;
  return withLock_(function () {
    var found = findRowById_('Announcements', id);
    if (!found) throw appError_('Announcement not found.', 404);
    var obj = found.object;
    if (Object.prototype.hasOwnProperty.call(updates, 'title')) obj.title = String(updates.title || '').trim();
    if (Object.prototype.hasOwnProperty.call(updates, 'body')) obj.body = String(updates.body || '').trim();
    if (Object.prototype.hasOwnProperty.call(updates, 'date')) obj.date = normalizeIsoDate_(updates.date) || obj.date;
    if (Object.prototype.hasOwnProperty.call(updates, 'pinned')) obj.pinned = toBool_(updates.pinned);
    if (Object.prototype.hasOwnProperty.call(updates, 'squad')) {
      var sq = normalizeSquad_(updates.squad || 'ALL');
      if (sq !== 'ALL' && SQUADS.indexOf(sq) === -1) throw appError_('Invalid squad.', 400);
      obj.squad = sq;
    }
    var sheet = getSpreadsheet_().getSheetByName('Announcements');
    var rowArr = objectToRow_('Announcements', obj);
    sheet.getRange(found.rowIndex, 1, 1, rowArr.length).setValues([rowArr]);
    appendLogUnlocked_(user.username, 'announcement_update', id);
    return { ok: true, announcement: obj };
  });
}

function handleDeleteAnnouncement_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var id = String(payload.id || '').trim();
  return withLock_(function () {
    var deleted = deleteRowById_('Announcements', id);
    if (!deleted) throw appError_('Announcement not found.', 404);
    appendLogUnlocked_(user.username, 'announcement_delete', id);
    return { ok: true, id: id };
  });
}

function handleListMeetings_(payload) {
  var user = requireAuth_(payload.token);
  var scopedTasks = scopeTasks_(readTabObjects_('Tasks'), user);
  var meetings = scopeMeetings_(readTabObjects_('Meetings'), scopedTasks, user);
  return { ok: true, meetings: meetings };
}

function handleCreateMeeting_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var title = String(payload.title || '').trim();
  var date = normalizeIsoDate_(payload.date || '');
  if (!title || !date) throw appError_('Meeting title and valid date are required.', 400);
  var time = String(payload.time || '').trim();
  var sourceNotesId = String(payload.source_notes_id || '').trim();
  var id = makeId_('MTG');
  var row = [id, date, time, title, sourceNotesId, nowIso_()];
  appendRowsBatch_('Meetings', [row]);
  appendLog_(user.username, 'meeting_create', id + ': ' + title);
  return { ok: true, meeting: rowToObject_('Meetings', row) };
}

function handleDeleteMeeting_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var id = String(payload.id || '').trim();
  return withLock_(function () {
    var deleted = deleteRowById_('Meetings', id);
    if (!deleted) throw appError_('Meeting not found.', 404);
    appendLogUnlocked_(user.username, 'meeting_delete', id);
    return { ok: true, id: id };
  });
}

function handleListEvents_(payload) {
  var user = requireAuth_(payload.token);
  var list = scopeBySquadOrAll_(readTabObjects_('Events'), user);
  return { ok: true, events: list };
}

function handleCreateEvent_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var name = String(payload.name || '').trim();
  var date = normalizeIsoDate_(payload.date || '');
  if (!name || !date) throw appError_('Event name and valid date are required.', 400);
  var squad = normalizeSquad_(payload.squad || 'ALL') || 'ALL';
  if (squad !== 'ALL' && SQUADS.indexOf(squad) === -1) {
    throw appError_('Invalid squad for event.', 400);
  }
  var notes = String(payload.notes || '').trim();
  var id = makeId_('EVT');
  var row = [id, name, date, squad, notes];
  appendRowsBatch_('Events', [row]);
  appendLog_(user.username, 'event_create', id + ': ' + name);
  return { ok: true, event: rowToObject_('Events', row) };
}

function handleDeleteEvent_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var id = String(payload.id || '').trim();
  return withLock_(function () {
    var deleted = deleteRowById_('Events', id);
    if (!deleted) throw appError_('Event not found.', 404);
    appendLogUnlocked_(user.username, 'event_delete', id);
    return { ok: true, id: id };
  });
}

function handleListMembers_(payload) {
  var user = requireAuth_(payload.token);
  var members = readTabObjects_('Members');
  if (user.role !== 'mentor') {
    members = members.filter(function (m) {
      return normalizeSquad_(m.squad) === user.squad;
    });
  }
  return { ok: true, members: members };
}

function handleMarkAttendance_(payload) {
  var user = requireAuth_(payload.token);
  var squad = normalizeSquad_(payload.squad || user.squad);
  if (SQUADS.indexOf(squad) === -1) {
    throw appError_('Invalid squad for attendance.', 400);
  }
  if (user.role !== 'mentor' && squad !== user.squad) {
    throw appError_('You can only mark attendance for your own squad.', 403);
  }
  var present = payload.present === false ? 'absent' : 'present';
  var meetingDate = normalizeIsoDate_(payload.date || todayIso_()) || todayIso_();
  appendLog_(user.username, 'attendance', squad + ' marked ' + present + ' for ' + meetingDate);
  return { ok: true, squad: squad, status: present, date: meetingDate };
}

// ============================================================================
// Mentor View & Log
// ============================================================================

function handleGetMentorView_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var tasks = readTabObjects_('Tasks');
  var logs = readTabObjects_('Log');
  return {
    ok: true,
    squadSummary: buildSquadSummary_(tasks, logs),
    recentLogs: logs.slice(-50).reverse()
  };
}

function handleListLogs_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var limit = Math.min(Math.max(Number(payload.limit || 100), 1), 500);
  var logs = readTabObjects_('Log');
  return { ok: true, logs: logs.slice(-limit).reverse() };
}

function buildSquadSummary_(tasks, logs) {
  var today = todayIso_();
  var summaryMap = {};
  for (var i = 0; i < SQUADS.length; i++) {
    summaryMap[SQUADS[i]] = {
      squad: SQUADS[i],
      total: 0,
      done: 0,
      inProgress: 0,
      todo: 0,
      overdue: 0,
      lastActivity: ''
    };
  }

  for (var t = 0; t < tasks.length; t++) {
    var task = tasks[t];
    var sq = normalizeSquad_(task.squad);
    if (!summaryMap[sq]) continue;
    var s = summaryMap[sq];
    s.total++;
    if (task.status === 'Done') s.done++;
    else if (task.status === 'In progress') s.inProgress++;
    else s.todo++;

    var dl = String(task.deadline || '').trim();
    if (task.status !== 'Done' && dl && dl < today) {
      s.overdue++;
    }
    var updated = String(task.updated_at || task.created_at || '');
    if (updated && updated > s.lastActivity) {
      s.lastActivity = updated;
    }
  }

  // Also factor in squad log entries for lastActivity
  for (var l = 0; l < logs.length; l++) {
    var log = logs[l];
    var detailSquad = normalizeSquad_(String(log.detail || '').split(':')[0]);
    if (summaryMap[detailSquad] && String(log.timestamp || '') > summaryMap[detailSquad].lastActivity) {
      summaryMap[detailSquad].lastActivity = String(log.timestamp || '');
    }
  }

  return SQUADS.map(function (sq) { return summaryMap[sq]; });
}

// ============================================================================
// AI Meeting Notes Parser (Groq) — Mentor Only
// ============================================================================

function handleListNotes_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);
  var notes = readTabObjects_('Notes').reverse();
  return { ok: true, notes: notes };
}

function handleAnalyseNotes_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);

  var rawText = String(payload.rawText || payload.text || '').trim();
  if (!rawText) {
    throw appError_('Please paste or upload meeting notes before analysing.', 400);
  }
  var uploadDate = normalizeIsoDate_(payload.uploadDate || todayIso_()) || todayIso_();
  var members = readTabObjects_('Members');

  var apiKey = PropertiesService.getScriptProperties().getProperty('GROQ_API_KEY');
  if (!apiKey || apiKey.indexOf('<PASTE_KEY') === 0) {
    throw appError_('GROQ_API_KEY is not configured in Script Properties.', 500);
  }
  var model = PropertiesService.getScriptProperties().getProperty('GROQ_MODEL') || DEFAULT_GROQ_MODEL;

  var prompt = buildParserPrompt_(rawText, uploadDate, members);
  var requestBody = {
    model: model,
    temperature: 0.1,
    max_tokens: 4096,
    response_format: { type: 'json_object' },
    messages: [
      {
        role: 'system',
        content: 'You are a strict JSON extractor for student committee meeting notes. Return ONLY valid JSON matching the requested schema. No prose, no markdown fences.'
      },
      {
        role: 'user',
        content: prompt
      }
    ]
  };
  if (model.indexOf('gpt-oss') !== -1) {
    requestBody.reasoning_effort = 'low';
  }

  var resp = UrlFetchApp.fetch(GROQ_ENDPOINT, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + apiKey
    },
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  });

  var code = resp.getResponseCode();
  var bodyText = resp.getContentText();
  if (code === 429) {
    return {
      ok: false,
      error: 'AI rate limit reached on the free tier. Please wait a minute and try again.'
    };
  }
  if (code < 200 || code >= 300) {
    var msg = 'AI service returned an error (HTTP ' + code + ').';
    try {
      var errObj = JSON.parse(bodyText);
      if (errObj && errObj.error && errObj.error.message) {
        msg = errObj.error.message;
      }
    } catch (e) {
      // Keep generic message
    }
    return { ok: false, error: msg, rawOutput: bodyText };
  }

  var rawContent = '';
  try {
    var apiJson = JSON.parse(bodyText);
    rawContent = apiJson.choices && apiJson.choices[0] && apiJson.choices[0].message
      ? String(apiJson.choices[0].message.content || '')
      : '';
  } catch (e) {
    return {
      ok: false,
      error: 'Unexpected response format from AI service. Nothing was saved.',
      rawOutput: bodyText
    };
  }

  // Pure parsing & matching helper — saves NOTHING to the Sheet.
  return parseAndNormalizeNotesOutput_(rawContent, uploadDate, members, model);
}

function buildParserPrompt_(rawText, uploadDate, members) {
  var weekday = getWeekdayName_(uploadDate);
  var memberList = members.map(function (m) {
    var v = m.name_variants ? ' (aliases: ' + m.name_variants + ')' : '';
    return '- ' + m.name + ' [' + m.squad + ']' + v;
  }).join('\n');

  return [
    'Upload date (reference for resolving relative dates): ' + uploadDate + ' (' + weekday + ').',
    '',
    'Valid squads: ' + SQUADS.join(', ') + '. (Map aliases like ACADS/Academics -> Academic, SM -> Social Media, etc.)',
    '',
    'Known members:',
    memberList || '(none listed yet)',
    '',
    'Extract strict JSON only with this exact shape:',
    '{',
    '  "meeting_date": "YYYY-MM-DD or null if missing/ambiguous",',
    '  "meeting_date_ambiguous": true/false,',
    '  "meeting_date_raw": "original date wording or null",',
    '  "meeting_time": "HH:MM (24h) or text or null",',
    '  "meeting_title": "short meeting title or null",',
    '  "announcements": [',
    '    { "title": "...", "body": "...", "date": "YYYY-MM-DD", "pinned": false, "squad": "ALL or squad name" }',
    '  ],',
    '  "events": [',
    '    { "name": "...", "date": "YYYY-MM-DD or null", "squad": "ALL or squad name", "notes": "..." }',
    '  ],',
    '  "tasks": [',
    '    {',
    '      "squad": "Social Media | Academic | Sports | CR | Cultural",',
    '      "title": "concise action item",',
    '      "owner_name": "name as mentioned or empty string",',
    '      "deadline": "YYYY-MM-DD or null",',
    '      "question_flag": true/false,',
    '      "source_sentence": "exact sentence from the notes"',
    '    }',
    '  ]',
    '}',
    '',
    'Rules:',
    '- Resolve relative dates (e.g. "tomorrow", "next Friday", "in 3 days") against ' + uploadDate + ' (' + weekday + ').',
    '- If the meeting date itself is missing, vague (e.g. "sometime next week"), or ambiguous (e.g. "05/06" with unclear day/month order), set "meeting_date": null and "meeting_date_ambiguous": true, and copy the phrase into "meeting_date_raw".',
    '- Set "question_flag": true when a task represents an open question, pending confirmation, or unresolved decision.',
    '- Keep "source_sentence" verbatim from the notes.',
    '- Return JSON only.',
    '',
    'MEETING NOTES:',
    rawText
  ].join('\n');
}

/**
 * Strips <think> blocks and ```json fences, parses JSON, resolves/validates
 * dates, and matches owners against Members + name_variants.
 * Never writes to the Sheet.
 */
function parseAndNormalizeNotesOutput_(rawContent, uploadDate, members, modelUsed) {
  var cleaned = stripModelWrappers_(rawContent);
  var parsed;
  try {
    parsed = JSON.parse(cleaned);
  } catch (e) {
    return {
      ok: false,
      error: 'AI output could not be parsed as valid JSON. Nothing was saved.',
      rawOutput: rawContent
    };
  }

  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    return {
      ok: false,
      error: 'AI output must be a JSON object. Nothing was saved.',
      rawOutput: rawContent
    };
  }

  var rawMeetingDate = parsed.meeting_date;
  var isoMeetingDate = rawMeetingDate ? normalizeIsoDate_(rawMeetingDate) : '';
  var dateAmbiguous = toBool_(parsed.meeting_date_ambiguous) || !isoMeetingDate;
  var needsDateConfirmation = dateAmbiguous;

  var rawTasks = Array.isArray(parsed.tasks) ? parsed.tasks : [];
  var tasks = [];
  var groupedBySquad = {};
  for (var s = 0; s < SQUADS.length; s++) {
    groupedBySquad[SQUADS[s]] = [];
  }
  var unassigned = [];

  for (var i = 0; i < rawTasks.length; i++) {
    var item = rawTasks[i] || {};
    var squad = normalizeSquad_(item.squad || '');
    if (SQUADS.indexOf(squad) === -1) {
      squad = 'Academic'; // fallback marked for mentor review
    }
    var ownerRaw = String(item.owner_name || item.owner || '').trim();
    var match = matchOwner_(ownerRaw, members, squad);
    var deadlineIso = item.deadline ? (normalizeIsoDate_(item.deadline) || resolveRelativeDate_(item.deadline, uploadDate)) : '';

    var normalizedTask = {
      tempId: 'TMP-' + (i + 1),
      squad: squad,
      title: String(item.title || '').trim(),
      owner_raw: ownerRaw,
      owner: match.matchedName,
      unmatched_owner: !match.matched,
      deadline: deadlineIso || '',
      question_flag: toBool_(item.question_flag),
      source_sentence: String(item.source_sentence || '').trim()
    };

    if (!normalizedTask.title) continue;

    tasks.push(normalizedTask);
    if (!match.matched) {
      unassigned.push(normalizedTask);
    }
    groupedBySquad[squad].push(normalizedTask);
  }

  var rawAnnouncements = Array.isArray(parsed.announcements) ? parsed.announcements : [];
  var announcements = rawAnnouncements.map(function (a) {
    var sq = normalizeSquad_(a.squad || 'ALL') || 'ALL';
    if (sq !== 'ALL' && SQUADS.indexOf(sq) === -1) sq = 'ALL';
    return {
      title: String(a.title || '').trim(),
      body: String(a.body || '').trim(),
      date: (a.date ? normalizeIsoDate_(a.date) : '') || isoMeetingDate || uploadDate,
      pinned: toBool_(a.pinned),
      squad: sq
    };
  }).filter(function (a) { return a.title; });

  var rawEvents = Array.isArray(parsed.events) ? parsed.events : [];
  var events = rawEvents.map(function (ev) {
    var sq = normalizeSquad_(ev.squad || 'ALL') || 'ALL';
    if (sq !== 'ALL' && SQUADS.indexOf(sq) === -1) sq = 'ALL';
    return {
      name: String(ev.name || '').trim(),
      date: ev.date ? (normalizeIsoDate_(ev.date) || resolveRelativeDate_(ev.date, uploadDate)) : '',
      squad: sq,
      notes: String(ev.notes || '').trim()
    };
  }).filter(function (ev) { return ev.name; });

  return {
    ok: true,
    model: modelUsed || DEFAULT_GROQ_MODEL,
    uploadDate: uploadDate,
    needsDateConfirmation: needsDateConfirmation,
    meeting: {
      date: isoMeetingDate || '',
      date_raw: String(parsed.meeting_date_raw || (dateAmbiguous ? (rawMeetingDate || '') : '')).trim(),
      date_ambiguous: dateAmbiguous,
      time: String(parsed.meeting_time || '').trim(),
      title: String(parsed.meeting_title || 'Committee Meeting').trim()
    },
    tasks: tasks,
    groupedBySquad: groupedBySquad,
    unassigned: unassigned,
    announcements: announcements,
    events: events
  };
}

function stripModelWrappers_(text) {
  var s = String(text || '').trim();
  // Remove <think>...</think> reasoning blocks if a model emits raw reasoning
  s = s.replace(/<think>[\s\S]*?<\/think>/gi, '').trim();
  // Strip ```json ... ``` or ``` ... ``` markdown code fences
  var fenceMatch = s.match(/^```(?:json)?\s*([\s\S]*?)\s*```$/i);
  if (fenceMatch) {
    s = fenceMatch[1].trim();
  }
  return s;
}

/**
 * Matches a name mentioned in meeting notes against Members.name and
 * comma-separated Members.name_variants (case-insensitive).
 */
function matchOwner_(rawName, members, preferredSquad) {
  var target = String(rawName || '').trim().toLowerCase();
  if (!target) {
    return { matched: false, matchedName: '' };
  }

  var squadFallback = null;
  for (var i = 0; i < members.length; i++) {
    var m = members[i];
    var canonical = String(m.name || '').trim();
    if (!canonical) continue;
    var candidates = [canonical.toLowerCase()];
    var variants = String(m.name_variants || '').split(',');
    for (var v = 0; v < variants.length; v++) {
      var trimmed = variants[v].trim().toLowerCase();
      if (trimmed) candidates.push(trimmed);
    }
    if (candidates.indexOf(target) !== -1) {
      if (!preferredSquad || normalizeSquad_(m.squad) === preferredSquad) {
        return { matched: true, matchedName: canonical };
      }
      if (!squadFallback) {
        squadFallback = canonical;
      }
    }
  }

  if (squadFallback) {
    return { matched: true, matchedName: squadFallback };
  }
  return { matched: false, matchedName: '' };
}

function handleApplyNotes_(payload) {
  var user = requireAuth_(payload.token);
  requireMentor_(user);

  var rawText = String(payload.rawText || '').trim();
  var meeting = payload.meeting || {};
  var meetingDate = normalizeIsoDate_(meeting.date || payload.confirmedDate || '');

  if (!meetingDate) {
    return {
      ok: false,
      needsDateConfirmation: true,
      error: 'Please confirm a valid meeting date (YYYY-MM-DD) before applying.'
    };
  }

  var tasks = Array.isArray(payload.tasks) ? payload.tasks : [];
  var announcements = Array.isArray(payload.announcements) ? payload.announcements : [];
  var events = Array.isArray(payload.events) ? payload.events : [];

  var now = nowIso_();
  var notesId = makeId_('NOTE');
  var meetingId = makeId_('MTG');
  var meetingTime = String(meeting.time || '').trim();
  var meetingTitle = String(meeting.title || 'Committee Meeting').trim();

  var taskRows = [];
  var annRows = [];
  var evtRows = [];
  var logRows = [];

  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    var title = String(t.title || '').trim();
    if (!title) continue;
    var squad = normalizeSquad_(t.squad || '');
    if (SQUADS.indexOf(squad) === -1) {
      throw appError_('Invalid squad on task "' + title + '".', 400);
    }
    var owner = String(t.owner || '').trim();
    var deadline = t.deadline ? normalizeIsoDate_(t.deadline) : '';
    var qFlag = toBool_(t.question_flag);
    var srcSentence = String(t.source_sentence || '').trim();
    var tid = makeId_('TASK');
    taskRows.push([
      tid, squad, title, owner, 'To do', deadline, qFlag,
      srcSentence, notesId, '', user.username, now, now
    ]);
    logRows.push([now, user.username, 'note_apply_task', squad + ': ' + title + ' (' + tid + ')']);
  }

  for (var a = 0; a < announcements.length; a++) {
    var an = announcements[a];
    var aTitle = String(an.title || '').trim();
    if (!aTitle) continue;
    var aSquad = normalizeSquad_(an.squad || 'ALL') || 'ALL';
    if (aSquad !== 'ALL' && SQUADS.indexOf(aSquad) === -1) aSquad = 'ALL';
    var aid = makeId_('ANN');
    annRows.push([
      aid, aTitle, String(an.body || '').trim(),
      normalizeIsoDate_(an.date || meetingDate) || meetingDate,
      toBool_(an.pinned), aSquad
    ]);
    logRows.push([now, user.username, 'note_apply_announcement', aid + ': ' + aTitle]);
  }

  for (var ev = 0; ev < events.length; ev++) {
    var eItem = events[ev];
    var eName = String(eItem.name || '').trim();
    if (!eName) continue;
    var eSquad = normalizeSquad_(eItem.squad || 'ALL') || 'ALL';
    if (eSquad !== 'ALL' && SQUADS.indexOf(eSquad) === -1) eSquad = 'ALL';
    var eid = makeId_('EVT');
    evtRows.push([
      eid, eName, eItem.date ? (normalizeIsoDate_(eItem.date) || '') : '',
      eSquad, String(eItem.notes || '').trim()
    ]);
    logRows.push([now, user.username, 'note_apply_event', eid + ': ' + eName]);
  }

  var meetingRow = [meetingId, meetingDate, meetingTime, meetingTitle, notesId, now];
  logRows.push([now, user.username, 'note_apply_meeting', meetingId + ': ' + meetingTitle + ' (' + meetingDate + ')']);

  var parsedSnapshot = JSON.stringify({
    meeting: { date: meetingDate, time: meetingTime, title: meetingTitle },
    tasksCount: taskRows.length,
    announcementsCount: annRows.length,
    eventsCount: evtRows.length
  });
  var noteRow = [notesId, user.username, now, rawText, parsedSnapshot, 'applied'];
  logRows.push([now, user.username, 'note_applied', notesId]);

  withLock_(function () {
    appendRowsBatchUnlocked_('Meetings', [meetingRow]);
    if (taskRows.length) appendRowsBatchUnlocked_('Tasks', taskRows);
    if (annRows.length) appendRowsBatchUnlocked_('Announcements', annRows);
    if (evtRows.length) appendRowsBatchUnlocked_('Events', evtRows);
    appendRowsBatchUnlocked_('Notes', [noteRow]);
    appendRowsBatchUnlocked_('Log', logRows);
  });

  return {
    ok: true,
    notesId: notesId,
    meetingId: meetingId,
    counts: {
      meetings: 1,
      tasks: taskRows.length,
      announcements: annRows.length,
      events: evtRows.length
    }
  };
}

// ============================================================================
// Calendar (.ics) Export
// ============================================================================

function handleGetIcs_(payload) {
  var user = requireAuth_(payload.token);
  var itemType = String(payload.type || '').trim().toLowerCase();
  var id = String(payload.id || '').trim();

  if (itemType === 'meeting') {
    var scopedTasks = scopeTasks_(readTabObjects_('Tasks'), user);
    var meetings = scopeMeetings_(readTabObjects_('Meetings'), scopedTasks, user);
    var mtg = meetings.filter(function (m) { return String(m.id) === id; })[0];
    if (!mtg) throw appError_('Meeting not found.', 404);
    var ics = buildIcsEvent_(mtg.id, mtg.title, mtg.date, mtg.time, 'Committee Meeting');
    return { ok: true, filename: mtg.id + '.ics', ics: ics };
  }

  if (itemType === 'task') {
    var tasks = scopeTasks_(readTabObjects_('Tasks'), user);
    var task = tasks.filter(function (t) { return String(t.id) === id; })[0];
    if (!task) throw appError_('Task not found.', 404);
    if (!task.deadline) throw appError_('Task has no deadline set.', 400);
    var desc = 'Squad: ' + task.squad + (task.owner ? '\\nOwner: ' + task.owner : '');
    var tIcs = buildIcsEvent_(task.id, task.title, task.deadline, '', desc);
    return { ok: true, filename: task.id + '.ics', ics: tIcs };
  }

  if (itemType === 'event') {
    var events = scopeBySquadOrAll_(readTabObjects_('Events'), user);
    var ev = events.filter(function (e) { return String(e.id) === id; })[0];
    if (!ev) throw appError_('Event not found.', 404);
    if (!ev.date) throw appError_('Event has no date set.', 400);
    var eIcs = buildIcsEvent_(ev.id, ev.name, ev.date, '', ev.notes || ('Squad: ' + ev.squad));
    return { ok: true, filename: ev.id + '.ics', ics: eIcs };
  }

  throw appError_('Unsupported calendar item type.', 400);
}

function buildIcsEvent_(uid, summary, dateIso, timeStr, description) {
  var compactDate = String(dateIso || '').replace(/-/g, '');
  var escSummary = escapeIcs_(summary || 'Committee Item');
  var escDesc = escapeIcs_(description || '');
  var lines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Committee Hub//EN',
    'BEGIN:VEVENT',
    'UID:' + uid + '@committee-hub',
    'DTSTAMP:' + formatUtcStamp_(new Date())
  ];

  var timeMatch = String(timeStr || '').match(/^(\d{1,2}):(\d{2})$/);
  if (timeMatch) {
    var hh = pad2_(Number(timeMatch[1]));
    var mm = pad2_(Number(timeMatch[2]));
    var endH = pad2_((Number(timeMatch[1]) + 1) % 24);
    lines.push('DTSTART:' + compactDate + 'T' + hh + mm + '00');
    lines.push('DTEND:' + compactDate + 'T' + endH + mm + '00');
  } else {
    lines.push('DTSTART;VALUE=DATE:' + compactDate);
    lines.push('DTEND;VALUE=DATE:' + addDaysIso_(dateIso, 1).replace(/-/g, ''));
  }

  lines.push('SUMMARY:' + escSummary);
  if (escDesc) lines.push('DESCRIPTION:' + escDesc);
  lines.push('END:VEVENT');
  lines.push('END:VCALENDAR');
  return lines.join('\r\n');
}

// ============================================================================
// Daily Email Reminder Trigger
// ============================================================================

function installDailyReminderTrigger() {
  var existing = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existing.length; i++) {
    if (existing[i].getHandlerFunction() === 'sendDailyReminders') {
      ScriptApp.deleteTrigger(existing[i]);
    }
  }
  ScriptApp.newTrigger('sendDailyReminders')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();
  return 'Daily reminder trigger installed';
}

function sendDailyReminders() {
  var today = todayIso_();
  var cutoff = addDaysIso_(today, 2);
  var tasks = readTabObjects_('Tasks');

  var dueByOwner = {};
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (t.status === 'Done') continue;
    var dl = normalizeIsoDate_(t.deadline || '');
    if (!dl || dl < today || dl > cutoff) continue;
    var owner = String(t.owner || 'Unassigned').trim() || 'Unassigned';
    if (!dueByOwner[owner]) dueByOwner[owner] = [];
    dueByOwner[owner].push(t);
  }

  var owners = Object.keys(dueByOwner);
  if (owners.length === 0) {
    appendLog_('system', 'daily_reminder', 'No tasks due in next 2 days');
    return { sent: 0 };
  }

  var emailMap = {};
  var rawMap = PropertiesService.getScriptProperties().getProperty('MEMBER_EMAILS_JSON');
  if (rawMap) {
    try {
      emailMap = JSON.parse(rawMap);
    } catch (e) {
      emailMap = {};
    }
  }

  var fallbackEmail = PropertiesService.getScriptProperties().getProperty('MENTOR_EMAIL') || '';
  if (!fallbackEmail) {
    try {
      fallbackEmail = Session.getActiveUser().getEmail() || '';
    } catch (e) {
      fallbackEmail = '';
    }
  }

  var sent = 0;
  var digestLines = [];

  for (var j = 0; j < owners.length; j++) {
    var person = owners[j];
    var list = dueByOwner[person];
    var lines = list.map(function (t) {
      return '- [' + t.squad + '] ' + t.title + ' (Due: ' + t.deadline + ', Status: ' + t.status + ')';
    });

    if (emailMap[person]) {
      MailApp.sendEmail(
        emailMap[person],
        'Committee Hub: Tasks due in the next 2 days',
        'Hi ' + person + ',\n\nHere are your tasks due between ' + today + ' and ' + cutoff + ':\n\n' +
        lines.join('\n') + '\n\n— Committee Hub'
      );
      sent++;
    } else {
      digestLines.push(person + ':\n' + lines.join('\n'));
    }
  }

  if (digestLines.length > 0 && fallbackEmail) {
    MailApp.sendEmail(
      fallbackEmail,
      'Committee Hub: Daily summary of tasks due in the next 2 days',
      'Tasks due between ' + today + ' and ' + cutoff + ':\n\n' + digestLines.join('\n\n')
    );
    sent++;
  }

  appendLog_('system', 'daily_reminder', 'Sent ' + sent + ' email(s) covering ' + owners.length + ' owner(s)');
  return { sent: sent, owners: owners.length };
}

// ============================================================================
// Scoping & Sheet Helpers
// ============================================================================

function scopeTasks_(tasks, user) {
  if (user.role === 'mentor') return tasks;
  return tasks.filter(function (t) {
    return normalizeSquad_(t.squad) === user.squad;
  });
}

function scopeBySquadOrAll_(rows, user) {
  if (user.role === 'mentor') return rows;
  return rows.filter(function (r) {
    var sq = normalizeSquad_(r.squad || '');
    return sq === user.squad || sq === 'ALL';
  });
}

function scopeMeetings_(meetings, scopedTasks, user) {
  if (user.role === 'mentor') return meetings;
  var noteIdsForSquad = {};
  for (var i = 0; i < scopedTasks.length; i++) {
    var nid = String(scopedTasks[i].source_notes_id || '').trim();
    if (nid) noteIdsForSquad[nid] = true;
  }
  return meetings.filter(function (m) {
    var nid = String(m.source_notes_id || '').trim();
    return !nid || noteIdsForSquad[nid];
  });
}

function getSpreadsheet_() {
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {
    // Fallback to openById below
  }
  return SpreadsheetApp.openById(SHEET_ID);
}

function readTabObjects_(tabName) {
  var sheet = getSpreadsheet_().getSheetByName(tabName);
  if (!sheet) return [];
  var headers = TAB_SCHEMAS[tabName];
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var out = [];
  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var isBlank = row.every(function (cell) { return cell === '' || cell === null || cell === undefined; });
    if (isBlank) continue;
    out.push(rowToObject_(tabName, row));
  }
  return out;
}

function rowToObject_(tabName, row) {
  var headers = TAB_SCHEMAS[tabName];
  var obj = {};
  for (var c = 0; c < headers.length; c++) {
    var key = headers[c];
    var val = row[c];
    if (val instanceof Date) {
      if (key === 'date' || key === 'deadline') {
        val = formatDateIso_(val);
      } else {
        val = val.toISOString();
      }
    }
    if (key === 'question_flag' || key === 'pinned') {
      val = toBool_(val);
    }
    obj[key] = val === undefined || val === null ? '' : val;
  }
  return obj;
}

function objectToRow_(tabName, obj) {
  var headers = TAB_SCHEMAS[tabName];
  return headers.map(function (h) {
    var v = obj[h];
    return v === undefined || v === null ? '' : v;
  });
}

function findRowById_(tabName, id) {
  var sheet = getSpreadsheet_().getSheetByName(tabName);
  if (!sheet) return null;
  var headers = TAB_SCHEMAS[tabName];
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      return { rowIndex: i + 2, object: rowToObject_(tabName, values[i]) };
    }
  }
  return null;
}

function deleteRowById_(tabName, id) {
  var found = findRowById_(tabName, id);
  if (!found) return null;
  var sheet = getSpreadsheet_().getSheetByName(tabName);
  sheet.deleteRow(found.rowIndex);
  return found.object;
}

function appendRowsBatch_(tabName, rows) {
  if (!rows || !rows.length) return;
  withLock_(function () {
    appendRowsBatchUnlocked_(tabName, rows);
  });
}

function appendRowsBatchUnlocked_(tabName, rows) {
  if (!rows || !rows.length) return;
  var sheet = getSpreadsheet_().getSheetByName(tabName);
  if (!sheet) {
    setupSheet();
    sheet = getSpreadsheet_().getSheetByName(tabName);
  }
  var startRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

function appendLog_(user, action, detail) {
  appendRowsBatch_('Log', [[nowIso_(), user, action, String(detail || '')]]);
}

function appendLogUnlocked_(user, action, detail) {
  appendRowsBatchUnlocked_('Log', [[nowIso_(), user, action, String(detail || '')]]);
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw appError_('The sheet is busy right now. Please try again in a moment.', 503);
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// Utilities & Date Helpers
// ============================================================================

function sha256Hex_(input) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(input),
    Utilities.Charset.UTF_8
  );
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function safeEquals_(a, b) {
  var sa = String(a);
  var sb = String(b);
  var len = Math.max(sa.length, sb.length);
  var diff = sa.length ^ sb.length;
  for (var i = 0; i < len; i++) {
    diff |= (sa.charCodeAt(i % Math.max(sa.length, 1)) || 0) ^ (sb.charCodeAt(i % Math.max(sb.length, 1)) || 0);
  }
  return diff === 0;
}

function generateToken_() {
  var u1 = Utilities.getUuid().replace(/-/g, '');
  var u2 = Utilities.getUuid().replace(/-/g, '');
  return u1 + u2;
}

function makeId_(prefix) {
  return prefix + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
}

function normalizeSquad_(value) {
  var k = String(value || '').trim().toLowerCase();
  if (!k) return '';
  if (SQUAD_ALIASES[k]) return SQUAD_ALIASES[k];
  for (var i = 0; i < SQUADS.length; i++) {
    if (SQUADS[i].toLowerCase() === k) return SQUADS[i];
  }
  return String(value || '').trim();
}

function normalizeStatus_(value) {
  var k = String(value || '').trim().toLowerCase();
  if (k === 'done' || k === 'completed') return 'Done';
  if (k === 'in progress' || k === 'in-progress' || k === 'doing') return 'In progress';
  if (k === 'to do' || k === 'todo' || k === 'pending' || !k) return 'To do';
  throw appError_('Status must be To do, In progress, or Done.', 400);
}

function toBool_(val) {
  if (val === true) return true;
  var s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1';
}

function normalizeIsoDate_(input) {
  if (!input) return '';
  if (input instanceof Date) return formatDateIso_(input);
  var s = String(input).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  var y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  var dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) {
    return '';
  }
  return m[1] + '-' + m[2] + '-' + m[3];
}

function resolveRelativeDate_(input, referenceIso) {
  var s = String(input || '').trim().toLowerCase();
  if (!s || !referenceIso) return '';
  var ref = parseIsoUtc_(referenceIso);
  if (!ref) return '';

  if (s === 'today') return referenceIso;
  if (s === 'tomorrow') return addDaysIso_(referenceIso, 1);
  if (s === 'yesterday') return addDaysIso_(referenceIso, -1);

  var inDays = s.match(/^in\s+(\d+)\s+days?$/);
  if (inDays) {
    return addDaysIso_(referenceIso, Number(inDays[1]));
  }

  var weekdays = { sunday: 0, monday: 1, tuesday: 2, wednesday: 3, thursday: 4, friday: 5, saturday: 6 };
  var wdMatch = s.match(/^(?:(next|this)\s+)?(sunday|monday|tuesday|wednesday|thursday|friday|saturday)$/);
  if (wdMatch) {
    var qualifier = wdMatch[1] || '';
    var targetDay = weekdays[wdMatch[2]];
    var currentDay = ref.getUTCDay();
    var delta = (targetDay - currentDay + 7) % 7;
    if (qualifier === 'next') {
      delta = delta === 0 ? 7 : delta + (targetDay <= currentDay ? 0 : 7);
    } else if (delta === 0) {
      delta = 7;
    }
    return addDaysIso_(referenceIso, delta);
  }
  return '';
}

function parseIsoUtc_(iso) {
  var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}

function formatDateIso_(dt) {
  return dt.getUTCFullYear() + '-' + pad2_(dt.getUTCMonth() + 1) + '-' + pad2_(dt.getUTCDate());
}

function addDaysIso_(iso, days) {
  var dt = parseIsoUtc_(iso);
  if (!dt) return '';
  dt.setUTCDate(dt.getUTCDate() + days);
  return formatDateIso_(dt);
}

function getWeekdayName_(iso) {
  var dt = parseIsoUtc_(iso);
  if (!dt) return '';
  var names = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  return names[dt.getUTCDay()];
}

function todayIso_() {
  try {
    var tz = getSpreadsheet_().getSpreadsheetTimeZone() || 'Asia/Kolkata';
    return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  } catch (e) {
    return formatDateIso_(new Date());
  }
}

function nowIso_() {
  return new Date().toISOString();
}

function pad2_(n) {
  return n < 10 ? '0' + n : String(n);
}

function escapeIcs_(s) {
  return String(s || '')
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\r?\n/g, '\\n');
}

function formatUtcStamp_(d) {
  return d.getUTCFullYear() +
    pad2_(d.getUTCMonth() + 1) +
    pad2_(d.getUTCDate()) + 'T' +
    pad2_(d.getUTCHours()) +
    pad2_(d.getUTCMinutes()) +
    pad2_(d.getUTCSeconds()) + 'Z';
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function appError_(message, status) {
  var err = new Error(message);
  err.status = status || 400;
  err.isAppError = true;
  return err;
}

function handleError_(err) {
  if (err && err.isAppError) {
    return { ok: false, status: err.status || 400, error: err.message };
  }
  var msg = String(err && err.message ? err.message : err || '');
  var lower = msg.toLowerCase();
  if (lower.indexOf('too many times') !== -1 ||
      lower.indexOf('quota') !== -1 ||
      lower.indexOf('rate limit') !== -1 ||
      lower.indexOf('limit exceeded') !== -1 ||
      lower.indexOf('429') !== -1) {
    return {
      ok: false,
      status: 429,
      error: 'Google Sheets or AI daily limit reached. Please wait a few minutes and try again.'
    };
  }
  return {
    ok: false,
    status: 500,
    error: 'Something went wrong while processing your request. Please try again.'
  };
}
