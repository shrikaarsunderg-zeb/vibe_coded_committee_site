/* ==========================================================================
   Committee Hub — Front-End Application (Plain JS, no build step)
   ========================================================================== */

(function () {
  'use strict';

  // Paste your deployed Google Apps Script Web App URL below.
  const API_URL = 'https://script.google.com/macros/s/AKfycbwrISBPevwY4r-9c3QfRhtP7nCmuwM8IEAceFogagvqsTnI51k1mqOPpqO2O5a922jQUw/exec';

  const SESSION_KEY = 'committee_hub_session';
  const CACHE_TTL_MS = 30 * 1000; // 30 seconds
  const SQUADS = ['Social Media', 'Academic', 'Sports', 'CR', 'Cultural'];
  const STATUSES = ['To do', 'In progress', 'Done'];
  const LOGIN_GENERIC_ERROR = 'Check your username, squad, and password';

  const state = {
    session: null,
    page: 'home',
    squadFilter: null, // mentor-only board filter
    dashboard: null,
    cacheAt: 0,
    countdownTimer: null,
    countdownTarget: null,
    attendanceToday: {}, // squad -> boolean
    notesPreview: null,
    notesRawText: ''
  };

  // --- DOM shortcuts ---
  const $ = (id) => document.getElementById(id);

  // --- Safe HTML escaping ---
  function esc(val) {
    return String(val === undefined || val === null ? '' : val)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function todayIso() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function addDaysIso(iso, days) {
    const parts = String(iso).split('-').map(Number);
    const dt = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
    dt.setUTCDate(dt.getUTCDate() + days);
    return dt.toISOString().slice(0, 10);
  }

  function formatShortDate(iso) {
    if (!iso) return 'No deadline';
    const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return String(iso);
    const dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
    return dt.toLocaleDateString('en-IN', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });
  }

  function formatTimestamp(ts) {
    if (!ts) return '—';
    const dt = new Date(ts);
    if (isNaN(dt.getTime())) return String(ts);
    return dt.toLocaleString('en-IN', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });
  }

  function getInitials(name, fallback) {
    const s = String(name || fallback || '').trim();
    if (!s) return '--';
    const parts = s.split(/\s+/).filter(Boolean);
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0][0] + parts[1][0]).toUpperCase();
  }

  // --- Toasts ---
  function toast(message, type) {
    const region = $('toast-region');
    if (!region) return;
    const el = document.createElement('div');
    el.className = 'toast ' + (type === 'error' ? 'is-error' : 'is-success');
    el.setAttribute('role', type === 'error' ? 'alert' : 'status');
    el.textContent = message;
    region.appendChild(el);
    setTimeout(() => {
      if (el.parentNode) el.parentNode.removeChild(el);
    }, 4200);
  }

  // --- Session management (12-hour expiry in sessionStorage) ---
  function loadSession() {
    try {
      const raw = sessionStorage.getItem(SESSION_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (!parsed || !parsed.token || !parsed.expiresAt || Date.now() > Number(parsed.expiresAt)) {
        sessionStorage.removeItem(SESSION_KEY);
        return null;
      }
      return parsed;
    } catch (e) {
      sessionStorage.removeItem(SESSION_KEY);
      return null;
    }
  }

  function saveSession(sessionObj) {
    state.session = sessionObj;
    sessionStorage.setItem(SESSION_KEY, JSON.stringify(sessionObj));
  }

  function clearSession() {
    state.session = null;
    state.dashboard = null;
    state.cacheAt = 0;
    state.squadFilter = null;
    state.notesPreview = null;
    state.notesRawText = '';
    if (state.countdownTimer) {
      clearInterval(state.countdownTimer);
      state.countdownTimer = null;
    }
    sessionStorage.removeItem(SESSION_KEY);
  }

  // --- API client (text/plain avoids CORS preflight on Apps Script) ---
  async function apiCall(action, payload) {
    const body = Object.assign({ action }, payload || {});
    if (state.session && state.session.token && action !== 'login') {
      if (Date.now() > Number(state.session.expiresAt)) {
        handleForceLogout('Session expired. Please sign in again.');
        throw new Error('Session expired.');
      }
      body.token = state.session.token;
    }

    let res;
    try {
      res = await fetch(API_URL, {
        method: 'POST',
        redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(body)
      });
    } catch (netErr) {
      throw new Error('Could not reach the server. Check your internet connection and try again.');
    }

    let data;
    try {
      data = await res.json();
    } catch (parseErr) {
      throw new Error('Received an unexpected response from the server.');
    }

    if (data && data.status === 401 && action !== 'login') {
      handleForceLogout(data.error || 'Session expired. Please sign in again.');
      throw new Error(data.error || 'Session expired.');
    }

    return data;
  }

  function handleForceLogout(msg) {
    clearSession();
    showLoginView();
    if (msg) {
      const errEl = $('login-error');
      errEl.textContent = msg;
      errEl.hidden = false;
    }
  }

  // --- Dashboard fetch with 30-second client cache ---
  async function loadDashboard(force) {
    const isFresh = state.dashboard && (Date.now() - state.cacheAt < CACHE_TTL_MS);
    if (!force && isFresh) {
      renderCurrentPage();
      return;
    }

    $('loading-skeleton').hidden = false;
    hideAllPages();

    try {
      const res = await apiCall('getDashboard');
      if (!res.ok) {
        toast(res.error || 'Failed to load workspace.', 'error');
        $('loading-skeleton').hidden = true;
        renderCurrentPage();
        return;
      }
      state.dashboard = res;
      state.cacheAt = Date.now();
      $('loading-skeleton').hidden = true;
      renderCurrentPage();
    } catch (err) {
      $('loading-skeleton').hidden = true;
      toast(err.message || 'Unable to load dashboard.', 'error');
    }
  }

  function invalidateCache() {
    state.cacheAt = 0;
  }

  // --- View Switching ---
  function showLoginView() {
    document.body.dataset.squad = 'ALL';
    $('app-shell').hidden = true;
    $('login-view').hidden = false;
    $('login-password').value = '';
    $('login-username').focus();
  }

  function showAppShell() {
    const user = state.session.user;
    document.body.dataset.squad = user.squad || 'ALL';
    $('login-view').hidden = true;
    $('app-shell').hidden = false;

    $('header-squad').textContent = user.role === 'mentor' ? 'All squads (Mentor)' : user.squad;
    $('header-avatar').textContent = getInitials(user.display_name, user.username);

    const isMentor = user.role === 'mentor';
    document.querySelectorAll('.mentor-only').forEach((el) => {
      el.hidden = !isMentor;
    });

    const taskSquadField = $('task-squad-field');
    const raiseForm = $('raise-task-form');
    if (isMentor) {
      taskSquadField.hidden = false;
      raiseForm.classList.remove('is-member');
    } else {
      taskSquadField.hidden = true;
      raiseForm.classList.add('is-member');
    }

    switchPage('home', false);
    loadDashboard(true);
  }

  function hideAllPages() {
    document.querySelectorAll('.page-view').forEach((p) => { p.hidden = true; });
  }

  function switchPage(page, shouldRender) {
    const isMentor = state.session && state.session.user.role === 'mentor';
    if ((page === 'notes' || page === 'mentor') && !isMentor) {
      page = 'home';
    }
    state.page = page;
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.classList.toggle('is-active', btn.dataset.page === page);
    });
    if (shouldRender !== false) {
      renderCurrentPage();
    }
  }

  function renderCurrentPage() {
    hideAllPages();
    if (!state.dashboard) return;

    const user = state.session.user;
    const effectiveSquad = (user.role === 'mentor' && state.squadFilter) ? state.squadFilter : user.squad;
    document.body.dataset.squad = effectiveSquad || 'ALL';

    if (state.page === 'home') {
      $('page-home').hidden = false;
      renderHome();
    } else if (state.page === 'meeting') {
      $('page-meeting').hidden = false;
      renderMeetingMode();
    } else if (state.page === 'notes' && user.role === 'mentor') {
      $('page-notes').hidden = false;
      renderNotesPreview();
    } else if (state.page === 'mentor' && user.role === 'mentor') {
      $('page-mentor').hidden = false;
      renderMentorView();
    }
  }

  // --- Data helpers ---
  function getVisibleTasks() {
    const all = (state.dashboard && state.dashboard.tasks) || [];
    if (state.session.user.role === 'mentor' && state.squadFilter) {
      return all.filter((t) => t.squad === state.squadFilter);
    }
    return all;
  }

  function getVisibleAnnouncements() {
    const all = (state.dashboard && state.dashboard.announcements) || [];
    if (state.session.user.role === 'mentor' && state.squadFilter) {
      return all.filter((a) => a.squad === state.squadFilter || a.squad === 'ALL');
    }
    return all;
  }

  function getMembersForSquad(squad) {
    const all = (state.dashboard && state.dashboard.members) || [];
    if (!squad || squad === 'ALL') return all;
    return all.filter((m) => m.squad === squad);
  }

  // --- Render: Home ---
  function renderHome() {
    const user = state.session.user;
    const isMentor = user.role === 'mentor';
    const banner = $('mentor-squad-banner');
    if (isMentor && state.squadFilter) {
      banner.hidden = false;
      $('mentor-squad-banner-text').textContent = `Viewing ${state.squadFilter} squad board`;
    } else {
      banner.hidden = true;
    }

    renderHeroCountdown();
    renderProgressAndReminders();
    renderAnnouncements();
    populateRaiseFormOwners();
    renderTaskBoard();
  }

  function renderHeroCountdown() {
    const today = todayIso();
    const meetings = ((state.dashboard && state.dashboard.meetings) || [])
      .map((m) => ({
        id: m.id,
        type: 'meeting',
        title: m.title,
        date: m.date,
        time: m.time || '',
        subtitle: m.time ? `Meeting · ${formatShortDate(m.date)} at ${m.time}` : `Meeting · ${formatShortDate(m.date)}`
      }))
      .filter((x) => x.date && x.date >= today);

    const events = ((state.dashboard && state.dashboard.events) || [])
      .map((e) => ({
        id: e.id,
        type: 'event',
        title: e.name,
        date: e.date,
        time: '',
        subtitle: `Event (${e.squad || 'ALL'}) · ${formatShortDate(e.date)}`
      }))
      .filter((x) => x.date && x.date >= today);

    const candidates = meetings.concat(events).sort((a, b) => {
      const ka = a.date + 'T' + (a.time || '09:00');
      const kb = b.date + 'T' + (b.time || '09:00');
      return ka.localeCompare(kb);
    });

    const next = candidates[0];
    const icsBtn = $('hero-ics-btn');
    const cdRow = $('hero-countdown');
    const emptyEl = $('hero-empty');

    if (state.countdownTimer) {
      clearInterval(state.countdownTimer);
      state.countdownTimer = null;
    }

    if (!next) {
      $('hero-title').textContent = 'No upcoming event';
      $('hero-meta').textContent = '';
      icsBtn.hidden = true;
      cdRow.hidden = true;
      emptyEl.hidden = false;
      const actionBtn = $('hero-empty-action');
      if (state.session.user.role === 'mentor') {
        actionBtn.textContent = 'Add via Notes';
        actionBtn.onclick = () => switchPage('notes');
      } else {
        actionBtn.textContent = 'Open Meeting mode';
        actionBtn.onclick = () => switchPage('meeting');
      }
      return;
    }

    emptyEl.hidden = true;
    cdRow.hidden = false;
    icsBtn.hidden = false;
    $('hero-title').textContent = next.title;
    $('hero-meta').textContent = next.subtitle;
    icsBtn.onclick = () => downloadIcs(next.type, next.id);

    const timeMatch = String(next.time || '').match(/^(\d{1,2}):(\d{2})$/);
    const hh = timeMatch ? String(timeMatch[1]).padStart(2, '0') : '09';
    const mm = timeMatch ? timeMatch[2] : '00';
    state.countdownTarget = new Date(`${next.date}T${hh}:${mm}:00`);

    function setCountdownValue(el, nextText) {
      if (el.textContent !== nextText) {
        const hadPrev = el.dataset.initialized === '1';
        el.textContent = nextText;
        el.dataset.initialized = '1';
        if (hadPrev) {
          el.classList.remove('is-ticking');
          void el.offsetWidth;
          el.classList.add('is-ticking');
        }
      }
    }

    function updateCountdown() {
      const diffMs = Math.max(0, state.countdownTarget.getTime() - Date.now());
      const totalMins = Math.floor(diffMs / 60000);
      const days = Math.floor(totalMins / 1440);
      const hours = Math.floor((totalMins % 1440) / 60);
      const mins = totalMins % 60;
      setCountdownValue($('cd-days'), String(days));
      setCountdownValue($('cd-hours'), String(hours));
      setCountdownValue($('cd-mins'), String(mins));
    }
    updateCountdown();
    state.countdownTimer = setInterval(updateCountdown, 30000);
  }

  function renderProgressAndReminders() {
    const tasks = getVisibleTasks();
    const total = tasks.length;
    const done = tasks.filter((t) => t.status === 'Done').length;
    const pct = total ? Math.round((done / total) * 100) : 0;

    $('progress-count').textContent = `${done} of ${total}`;
    $('progress-fill').style.width = `${pct}%`;
    $('progress-pct').textContent = `${pct}% Done`;
    $('progress-bar-wrap').setAttribute('aria-valuenow', String(pct));

    const today = todayIso();
    const weekAhead = addDaysIso(today, 7);
    const due = tasks
      .filter((t) => t.status !== 'Done' && t.deadline && t.deadline <= weekAhead)
      .sort((a, b) => String(a.deadline).localeCompare(String(b.deadline)));

    const listEl = $('reminders-list');
    if (due.length === 0) {
      listEl.innerHTML = `
        <div class="empty-state">
          <p class="muted small-text">Nothing overdue or due in the next 7 days.</p>
          <button type="button" class="btn btn-ghost btn-sm" data-focus="task-title">Raise a task</button>
        </div>`;
      const btn = listEl.querySelector('[data-focus]');
      if (btn) btn.addEventListener('click', () => $('task-title').focus());
      return;
    }

    listEl.innerHTML = due.map((t) => {
      const isOverdue = t.deadline < today;
      const badge = isOverdue
        ? `<span class="tag-pill badge-danger">Overdue</span>`
        : `<span class="tag-pill">${esc(t.deadline === today ? 'Due today' : formatShortDate(t.deadline))}</span>`;
      return `
        <div class="list-item ${isOverdue ? 'is-overdue' : ''}">
          <div class="list-item-row">
            <span>${esc(t.title)}</span>
            ${badge}
          </div>
          <div class="list-item-row muted small-text">
            <span>${esc(t.squad)} · ${esc(t.owner || 'Unassigned')}</span>
            <button type="button" class="btn btn-ghost btn-sm" data-ics-type="task" data-ics-id="${esc(t.id)}">.ics</button>
          </div>
        </div>`;
    }).join('');

    listEl.querySelectorAll('[data-ics-id]').forEach((btn) => {
      btn.addEventListener('click', () => downloadIcs(btn.dataset.icsType, btn.dataset.icsId));
    });
  }

  function renderAnnouncements() {
    const list = getVisibleAnnouncements().slice().sort((a, b) => {
      const ap = a.pinned ? 1 : 0;
      const bp = b.pinned ? 1 : 0;
      if (ap !== bp) return bp - ap;
      return String(b.date || '').localeCompare(String(a.date || ''));
    });

    const container = $('announcements-list');
    if (list.length === 0) {
      const cta = state.session.user.role === 'mentor'
        ? `<button type="button" class="btn btn-secondary btn-sm" id="ann-empty-btn">Parse meeting notes</button>`
        : `<button type="button" class="btn btn-ghost btn-sm" id="ann-empty-btn">Refresh board</button>`;
      container.innerHTML = `
        <div class="empty-state">
          <p class="muted small-text">No announcements posted yet.</p>
          ${cta}
        </div>`;
      const btn = $('ann-empty-btn');
      if (btn) {
        btn.addEventListener('click', () => {
          if (state.session.user.role === 'mentor') switchPage('notes');
          else loadDashboard(true);
        });
      }
      return;
    }

    container.innerHTML = list.map((a) => `
      <div class="list-item">
        <div class="list-item-row">
          <strong>${esc(a.title)}</strong>
          <div>
            ${a.pinned ? '<span class="tag-pill badge-pinned">Pinned</span>' : ''}
            <span class="tag-pill">${esc(a.squad || 'ALL')}</span>
          </div>
        </div>
        ${a.body ? `<p class="muted small-text">${esc(a.body)}</p>` : ''}
        <span class="muted small-text">${esc(formatShortDate(a.date))}</span>
      </div>`).join('');
  }

  function populateRaiseFormOwners() {
    const user = state.session.user;
    const isMentor = user.role === 'mentor';
    const squadSelect = $('task-squad');
    if (isMentor && state.squadFilter) {
      squadSelect.value = state.squadFilter;
    }
    const targetSquad = isMentor ? squadSelect.value : user.squad;
    $('raise-squad-tag').textContent = targetSquad;

    const members = getMembersForSquad(targetSquad);
    const ownerSelect = $('task-owner');
    const prev = ownerSelect.value;
    ownerSelect.innerHTML = '<option value="">Unassigned</option>' +
      members.map((m) => `<option value="${esc(m.name)}">${esc(m.name)}${m.role_in_squad ? ` (${esc(m.role_in_squad)})` : ''}</option>`).join('');
    if (prev && members.some((m) => m.name === prev)) {
      ownerSelect.value = prev;
    }
  }

  function renderTaskBoard() {
    const tasks = getVisibleTasks();
    const today = todayIso();
    const groups = {
      'To do': [],
      'In progress': [],
      'Done': []
    };

    tasks.forEach((t) => {
      const st = STATUSES.includes(t.status) ? t.status : 'To do';
      groups[st].push(t);
    });

    $('count-todo').textContent = String(groups['To do'].length);
    $('count-inprogress').textContent = String(groups['In progress'].length);
    $('count-done').textContent = String(groups['Done'].length);

    const colMap = {
      'To do': $('col-todo'),
      'In progress': $('col-inprogress'),
      'Done': $('col-done')
    };

    Object.keys(colMap).forEach((status) => {
      const el = colMap[status];
      const items = groups[status];
      if (items.length === 0) {
        el.innerHTML = `
          <div class="empty-state">
            <p class="muted small-text">No tasks in ${esc(status)}.</p>
            ${status === 'To do' ? '<button type="button" class="btn btn-ghost btn-sm" data-focus="task-title">Add a task</button>' : '<span class="muted small-text">Move a task here using its status menu.</span>'}
          </div>`;
        const focusBtn = el.querySelector('[data-focus]');
        if (focusBtn) focusBtn.addEventListener('click', () => $('task-title').focus());
        return;
      }

      el.innerHTML = items.map((t) => {
        const isOverdue = t.status !== 'Done' && t.deadline && t.deadline < today;
        const isMentor = state.session.user.role === 'mentor';
        return `
          <article class="task-card fade-rise" data-squad="${esc(t.squad)}" data-task-id="${esc(t.id)}">
            <div class="list-item-row">
              <h4 class="task-title">${esc(t.title)}</h4>
              ${t.question_flag ? '<span class="tag-pill badge-question">Question</span>' : ''}
            </div>

            <div class="task-meta">
              <span>${esc(t.squad)}</span>
              <span>Owner: ${esc(t.owner || 'Unassigned')}</span>
              <span class="${isOverdue ? 'overdue-text' : ''}">Due: ${esc(formatShortDate(t.deadline))}</span>
            </div>

            ${t.source_sentence ? `
              <button type="button" class="source-toggle" aria-expanded="false" data-source-toggle="${esc(t.id)}">Source</button>
              <div class="source-box" id="source-${esc(t.id)}" hidden>${esc(t.source_sentence)}</div>
            ` : ''}

            <div class="task-controls">
              <label for="status-${esc(t.id)}" class="visually-hidden">Status for ${esc(t.title)}</label>
              <select id="status-${esc(t.id)}" data-status-select="${esc(t.id)}">
                ${STATUSES.map((s) => `<option value="${esc(s)}" ${s === t.status ? 'selected' : ''}>${esc(s)}</option>`).join('')}
              </select>
              ${t.deadline ? `<button type="button" class="btn btn-ghost btn-sm" data-ics-type="task" data-ics-id="${esc(t.id)}">.ics</button>` : ''}
              ${isMentor ? `<button type="button" class="btn btn-danger btn-sm" data-delete-task="${esc(t.id)}">Delete</button>` : ''}
            </div>

            <div class="handover-wrap">
              <label for="handover-${esc(t.id)}">Handover note</label>
              <div class="handover-row">
                <input id="handover-${esc(t.id)}" type="text" value="${esc(t.handover_note || '')}" placeholder="Add context for next owner">
                <button type="button" class="btn btn-secondary btn-sm" data-save-handover="${esc(t.id)}">Save</button>
              </div>
            </div>
          </article>`;
      }).join('');

      el.querySelectorAll('[data-source-toggle]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const box = $('source-' + btn.dataset.sourceToggle);
          const nextHidden = !box.hidden;
          box.hidden = nextHidden;
          btn.setAttribute('aria-expanded', String(!nextHidden));
        });
      });

      el.querySelectorAll('[data-status-select]').forEach((sel) => {
        sel.addEventListener('change', () => updateTaskField(sel.dataset.statusSelect, { status: sel.value }, sel));
      });

      el.querySelectorAll('[data-save-handover]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const tid = btn.dataset.saveHandover;
          const input = $('handover-' + tid);
          updateTaskField(tid, { handover_note: input.value }, btn);
        });
      });

      el.querySelectorAll('[data-ics-id]').forEach((btn) => {
        btn.addEventListener('click', () => downloadIcs(btn.dataset.icsType, btn.dataset.icsId));
      });

      el.querySelectorAll('[data-delete-task]').forEach((btn) => {
        btn.addEventListener('click', () => deleteTask(btn.dataset.deleteTask, btn));
      });
    });
  }

  async function updateTaskField(id, updates, controlEl) {
    if (controlEl) controlEl.disabled = true;
    try {
      const res = await apiCall('updateTask', Object.assign({ id }, updates));
      if (!res.ok) {
        toast(res.error || 'Could not update task.', 'error');
        return;
      }
      invalidateCache();
      toast('Task updated.', 'success');
      await loadDashboard(true);
    } catch (err) {
      toast(err.message || 'Could not update task.', 'error');
    } finally {
      if (controlEl) controlEl.disabled = false;
    }
  }

  async function deleteTask(id, btn) {
    btn.disabled = true;
    try {
      const res = await apiCall('deleteTask', { id });
      if (!res.ok) {
        toast(res.error || 'Could not delete task.', 'error');
        return;
      }
      invalidateCache();
      toast('Task deleted.', 'success');
      await loadDashboard(true);
    } catch (err) {
      toast(err.message || 'Could not delete task.', 'error');
    } finally {
      btn.disabled = false;
    }
  }

  async function downloadIcs(type, id) {
    try {
      const res = await apiCall('getIcs', { type, id });
      if (!res.ok) {
        toast(res.error || 'Could not generate calendar file.', 'error');
        return;
      }
      const blob = new Blob([res.ics], { type: 'text/calendar;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = res.filename || 'committee-item.ics';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      toast('Calendar invite downloaded.', 'success');
    } catch (err) {
      toast(err.message || 'Could not download calendar invite.', 'error');
    }
  }

  // --- Render: Meeting Mode ---
  function renderMeetingMode() {
    const today = todayIso();
    const weekAhead = addDaysIso(today, 7);
    const tasks = getVisibleTasks();
    const user = state.session.user;

    $('attendance-date').textContent = formatShortDate(today);
    const attSquads = user.role === 'mentor' ? SQUADS : [user.squad];
    const attGrid = $('attendance-grid');
    attGrid.innerHTML = attSquads.map((sq) => {
      const present = Boolean(state.attendanceToday[sq]);
      return `
        <button type="button" class="btn btn-secondary attendance-btn ${present ? 'is-present' : ''}" data-att-squad="${esc(sq)}">
          <span>${esc(sq)}</span>
          <span>${present ? 'Present' : 'Mark present'}</span>
        </button>`;
    }).join('');

    attGrid.querySelectorAll('[data-att-squad]').forEach((btn) => {
      btn.addEventListener('click', () => markAttendance(btn.dataset.attSquad, btn));
    });

    const overdue = tasks.filter((t) => t.status !== 'Done' && t.deadline && t.deadline < today);
    const thisWeek = tasks.filter((t) => t.status !== 'Done' && t.deadline && t.deadline >= today && t.deadline <= weekAhead);
    const questions = tasks.filter((t) => t.question_flag && t.status !== 'Done');

    $('mtg-overdue-count').textContent = String(overdue.length);
    $('mtg-week-count').textContent = String(thisWeek.length);
    $('mtg-questions-count').textContent = String(questions.length);

    renderMeetingList($('mtg-overdue-list'), overdue, 'No overdue tasks.', 'Back to task board');
    renderMeetingList($('mtg-week-list'), thisWeek, 'No tasks due this week.', 'Back to task board');
    renderMeetingList($('mtg-questions-list'), questions, 'No open questions flagged.', 'Back to task board');
  }

  function renderMeetingList(container, items, emptyText, actionText) {
    if (items.length === 0) {
      container.innerHTML = `
        <div class="empty-state">
          <p class="muted">${esc(emptyText)}</p>
          <button type="button" class="btn btn-ghost btn-sm">${esc(actionText)}</button>
        </div>`;
      container.querySelector('button').addEventListener('click', () => switchPage('home'));
      return;
    }

    container.innerHTML = items.map((t) => `
      <div class="meeting-item">
        <div class="list-item-row">
          <span class="meeting-item-title">${esc(t.title)}</span>
          <span class="tag-pill">${esc(t.squad)}</span>
        </div>
        <span class="meeting-item-meta">${esc(t.owner || 'Unassigned')} · ${esc(formatShortDate(t.deadline))} · ${esc(t.status)}</span>
      </div>`).join('');
  }

  async function markAttendance(squad, btn) {
    btn.disabled = true;
    try {
      const res = await apiCall('markAttendance', { squad, present: true, date: todayIso() });
      if (!res.ok) {
        toast(res.error || 'Could not save attendance.', 'error');
        return;
      }
      state.attendanceToday[squad] = true;
      invalidateCache();
      toast(`${squad} marked present.`, 'success');
      renderMeetingMode();
    } catch (err) {
      toast(err.message || 'Could not save attendance.', 'error');
    } finally {
      btn.disabled = false;
    }
  }

  // --- Notes Page (Mentor Only) ---
  async function handleAnalyseNotes() {
    const rawText = $('notes-input').value.trim();
    if (!rawText) {
      toast('Paste or upload meeting notes first.', 'error');
      $('notes-input').focus();
      return;
    }

    state.notesRawText = rawText;
    $('notes-error-card').hidden = true;
    $('notes-preview').hidden = true;
    $('notes-skeleton').hidden = false;
    $('analyse-notes-btn').disabled = true;

    try {
      const res = await apiCall('analyseNotes', { rawText, uploadDate: todayIso() });
      $('notes-skeleton').hidden = true;
      if (!res.ok) {
        $('notes-error-msg').textContent = res.error || 'Could not analyse notes. Nothing was saved.';
        $('notes-raw-output').value = res.rawOutput || '';
        $('notes-error-card').hidden = false;
        toast(res.error || 'Parse failed. Nothing was saved.', 'error');
        return;
      }
      state.notesPreview = res;
      renderNotesPreview();
      toast(res.needsDateConfirmation ? 'Notes parsed. Confirm the meeting date to continue.' : 'Notes parsed. Review and click Apply.', 'success');
    } catch (err) {
      $('notes-skeleton').hidden = true;
      toast(err.message || 'Could not reach AI parser.', 'error');
    } finally {
      $('analyse-notes-btn').disabled = false;
    }
  }

  function renderNotesPreview() {
    const preview = state.notesPreview;
    if (!preview) {
      $('notes-preview').hidden = true;
      return;
    }

    $('notes-preview').hidden = false;
    $('preview-model-tag').textContent = `Model: ${preview.model || 'Groq'}`;
    $('preview-mtg-title').value = preview.meeting.title || 'Committee Meeting';
    $('preview-mtg-date').value = preview.meeting.date || '';
    $('preview-mtg-time').value = preview.meeting.time || '';

    const confirmCard = $('confirm-date-card');
    if (preview.needsDateConfirmation) {
      confirmCard.hidden = false;
      $('confirm-date-hint').textContent = preview.meeting.date_raw
        ? `Date "${preview.meeting.date_raw}" is missing or ambiguous. Nothing is saved until confirmed.`
        : 'The meeting date is missing. Nothing is saved until confirmed.';
      $('confirmed-meeting-date').value = preview.meeting.date || '';
    } else {
      confirmCard.hidden = true;
    }

    // Recompute unmatched queue from current preview.tasks
    const unassigned = preview.tasks.filter((t) => t.unmatched_owner || !t.owner);
    const unCard = $('unassigned-card');
    if (unassigned.length > 0) {
      unCard.hidden = false;
      $('unassigned-count').textContent = String(unassigned.length);
      $('unassigned-list').innerHTML = unassigned.map((t) => `
        <div class="list-item">
          <div class="list-item-row">
            <strong>${esc(t.title)}</strong>
            <span class="tag-pill badge-question">${esc(t.owner_raw || 'No name')}</span>
          </div>
          <span class="muted small-text">${esc(t.squad)} · Assign below before applying.</span>
        </div>`).join('');
    } else {
      unCard.hidden = true;
    }

    // Grouped by squad
    const allMembers = (state.dashboard && state.dashboard.members) || [];
    const groupsEl = $('preview-squad-groups');
    groupsEl.innerHTML = SQUADS.map((sq) => {
      const items = preview.tasks.filter((t) => t.squad === sq);
      if (items.length === 0) return '';
      const sqMembers = allMembers.filter((m) => m.squad === sq);
      return `
        <article class="card fade-rise">
          <div class="card-head">
            <h3><span class="squad-dot" data-squad="${esc(sq)}"></span>${esc(sq)}</h3>
            <span class="count-pill">${items.length}</span>
          </div>
          <div class="stack-sm">
            ${items.map((t) => {
              const memberOptions = '<option value="">Unassigned</option>' +
                sqMembers.map((m) => `<option value="${esc(m.name)}" ${m.name === t.owner ? 'selected' : ''}>${esc(m.name)}</option>`).join('') +
                (t.owner && !sqMembers.some((m) => m.name === t.owner) ? `<option value="${esc(t.owner)}" selected>${esc(t.owner)}</option>` : '');
              return `
                <div class="preview-task-row" data-temp-id="${esc(t.tempId)}">
                  <div class="preview-task-grid">
                    <div class="field">
                      <label for="pt-title-${esc(t.tempId)}">Title</label>
                      <input id="pt-title-${esc(t.tempId)}" type="text" data-pt-field="title" value="${esc(t.title)}">
                    </div>
                    <div class="field">
                      <label for="pt-squad-${esc(t.tempId)}">Squad</label>
                      <select id="pt-squad-${esc(t.tempId)}" data-pt-field="squad">
                        ${SQUADS.map((s) => `<option value="${esc(s)}" ${s === t.squad ? 'selected' : ''}>${esc(s)}</option>`).join('')}
                      </select>
                    </div>
                    <div class="field">
                      <label for="pt-owner-${esc(t.tempId)}">Owner</label>
                      <select id="pt-owner-${esc(t.tempId)}" data-pt-field="owner">${memberOptions}</select>
                    </div>
                    <div class="field">
                      <label for="pt-dl-${esc(t.tempId)}">Deadline</label>
                      <input id="pt-dl-${esc(t.tempId)}" type="date" data-pt-field="deadline" value="${esc(t.deadline || '')}">
                    </div>
                  </div>
                  <div class="list-item-row">
                    <span class="muted small-text">${t.source_sentence ? `Source: "${esc(t.source_sentence)}"` : 'No source sentence'}</span>
                    <div class="row-actions">
                      ${t.question_flag ? '<span class="tag-pill badge-question">Question</span>' : ''}
                      <button type="button" class="btn btn-danger btn-sm" data-remove-task="${esc(t.tempId)}">Remove</button>
                    </div>
                  </div>
                </div>`;
            }).join('')}
          </div>
        </article>`;
    }).join('');

    groupsEl.querySelectorAll('[data-pt-field]').forEach((input) => {
      input.addEventListener('change', () => {
        const row = input.closest('[data-temp-id]');
        const task = preview.tasks.find((t) => t.tempId === row.dataset.tempId);
        if (!task) return;
        const field = input.dataset.ptField;
        task[field] = input.value;
        if (field === 'owner') {
          task.unmatched_owner = !input.value;
        }
        renderNotesPreview();
      });
    });

    groupsEl.querySelectorAll('[data-remove-task]').forEach((btn) => {
      btn.addEventListener('click', () => {
        preview.tasks = preview.tasks.filter((t) => t.tempId !== btn.dataset.removeTask);
        renderNotesPreview();
      });
    });

    // Announcements preview
    const anns = preview.announcements || [];
    $('preview-ann-count').textContent = String(anns.length);
    $('preview-ann-list').innerHTML = anns.length === 0
      ? '<p class="muted small-text">No announcements detected.</p>'
      : anns.map((a, idx) => `
          <div class="list-item">
            <div class="list-item-row">
              <strong>${esc(a.title)}</strong>
              <button type="button" class="btn btn-ghost btn-sm" data-remove-ann="${idx}">Remove</button>
            </div>
            ${a.body ? `<p class="muted small-text">${esc(a.body)}</p>` : ''}
            <span class="muted small-text">${esc(a.squad || 'ALL')} · ${esc(formatShortDate(a.date))}</span>
          </div>`).join('');

    $('preview-ann-list').querySelectorAll('[data-remove-ann]').forEach((btn) => {
      btn.addEventListener('click', () => {
        preview.announcements.splice(Number(btn.dataset.removeAnn), 1);
        renderNotesPreview();
      });
    });

    // Events preview
    const evts = preview.events || [];
    $('preview-evt-count').textContent = String(evts.length);
    $('preview-evt-list').innerHTML = evts.length === 0
      ? '<p class="muted small-text">No events detected.</p>'
      : evts.map((ev, idx) => `
          <div class="list-item">
            <div class="list-item-row">
              <strong>${esc(ev.name)}</strong>
              <button type="button" class="btn btn-ghost btn-sm" data-remove-evt="${idx}">Remove</button>
            </div>
            <span class="muted small-text">${esc(ev.squad || 'ALL')} · ${esc(formatShortDate(ev.date))}</span>
          </div>`).join('');

    $('preview-evt-list').querySelectorAll('[data-remove-evt]').forEach((btn) => {
      btn.addEventListener('click', () => {
        preview.events.splice(Number(btn.dataset.removeEvt), 1);
        renderNotesPreview();
      });
    });

    $('apply-summary').textContent = `Ready to write 1 meeting, ${preview.tasks.length} task(s), ${anns.length} announcement(s), and ${evts.length} event(s).`;
    $('apply-notes-btn').disabled = Boolean(preview.needsDateConfirmation);
  }

  async function handleApplyNotes() {
    const preview = state.notesPreview;
    if (!preview) return;
    const dateVal = $('preview-mtg-date').value.trim();
    if (!dateVal || preview.needsDateConfirmation) {
      toast('Confirm the meeting date before applying.', 'error');
      $('confirmed-meeting-date').focus();
      return;
    }

    $('apply-notes-btn').disabled = true;
    try {
      const res = await apiCall('applyNotes', {
        rawText: state.notesRawText,
        meeting: {
          title: $('preview-mtg-title').value.trim() || 'Committee Meeting',
          date: dateVal,
          time: $('preview-mtg-time').value.trim()
        },
        tasks: preview.tasks,
        announcements: preview.announcements || [],
        events: preview.events || []
      });
      if (!res.ok) {
        toast(res.error || 'Could not apply notes.', 'error');
        $('apply-notes-btn').disabled = false;
        return;
      }
      state.notesPreview = null;
      state.notesRawText = '';
      $('notes-input').value = '';
      $('notes-preview').hidden = true;
      invalidateCache();
      toast(`Applied ${res.counts.tasks} task(s), ${res.counts.announcements} announcement(s), ${res.counts.events} event(s).`, 'success');
      await loadDashboard(true);
      switchPage('home');
    } catch (err) {
      toast(err.message || 'Could not apply notes.', 'error');
      $('apply-notes-btn').disabled = false;
    }
  }

  // --- Mentor View ---
  function renderMentorView() {
    const summary = (state.dashboard && state.dashboard.squadSummary) || [];
    const logs = (state.dashboard && state.dashboard.recentLogs) || [];

    const tbody = $('mentor-squads-tbody');
    tbody.innerHTML = summary.map((row) => `
      <tr tabindex="0" data-open-squad="${esc(row.squad)}">
        <td><span class="squad-dot" data-squad="${esc(row.squad)}"></span>${esc(row.squad)}</td>
        <td>${row.total}</td>
        <td>${row.done}</td>
        <td>${row.inProgress}</td>
        <td class="${row.overdue > 0 ? 'overdue-text' : ''}">${row.overdue}</td>
        <td class="muted small-text">${esc(formatTimestamp(row.lastActivity))}</td>
      </tr>`).join('');

    tbody.querySelectorAll('[data-open-squad]').forEach((tr) => {
      const open = () => {
        state.squadFilter = tr.dataset.openSquad;
        switchPage('home');
      };
      tr.addEventListener('click', open);
      tr.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          open();
        }
      });
    });

    $('log-count').textContent = String(logs.length);
    const logsEl = $('mentor-logs-list');
    if (logs.length === 0) {
      logsEl.innerHTML = `
        <div class="empty-state">
          <p class="muted small-text">No log entries recorded yet.</p>
          <button type="button" class="btn btn-ghost btn-sm" id="log-refresh-btn">Refresh</button>
        </div>`;
      $('log-refresh-btn').addEventListener('click', () => loadDashboard(true));
      return;
    }

    logsEl.innerHTML = logs.map((l) => `
      <div class="list-item">
        <div class="list-item-row">
          <strong>${esc(l.action)}</strong>
          <span class="muted small-text">${esc(formatTimestamp(l.timestamp))}</span>
        </div>
        <span class="muted small-text">${esc(l.user)} — ${esc(l.detail)}</span>
      </div>`).join('');
  }

  // --- Event Listeners ---
  function bindEvents() {
    // Login form
    $('login-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      const errEl = $('login-error');
      errEl.hidden = true;

      const username = $('login-username').value.trim();
      const squad = $('login-squad').value;
      const password = $('login-password').value;

      if (!username || !squad || !password) {
        errEl.textContent = LOGIN_GENERIC_ERROR;
        errEl.hidden = false;
        return;
      }

      const btn = $('login-submit');
      btn.disabled = true;
      try {
        const res = await apiCall('login', { username, squad, password });
        if (!res.ok) {
          errEl.textContent = res.error || LOGIN_GENERIC_ERROR;
          errEl.hidden = false;
          return;
        }
        saveSession({
          token: res.token,
          expiresAt: res.expiresAt,
          user: res.user
        });
        toast(`Welcome, ${res.user.display_name || res.user.username}.`, 'success');
        showAppShell();
      } catch (err) {
        errEl.textContent = err.message || LOGIN_GENERIC_ERROR;
        errEl.hidden = false;
      } finally {
        btn.disabled = false;
      }
    });

    // Logout
    $('logout-btn').addEventListener('click', async () => {
      try {
        await apiCall('logout');
      } catch (e) {
        // Proceed with client logout regardless
      }
      clearSession();
      showLoginView();
      toast('Signed out.', 'success');
    });

    // Refresh
    $('refresh-btn').addEventListener('click', () => loadDashboard(true));

    // Nav tabs
    document.querySelectorAll('.nav-tab').forEach((btn) => {
      btn.addEventListener('click', () => switchPage(btn.dataset.page));
    });

    // Clear mentor squad filter
    $('clear-squad-filter').addEventListener('click', () => {
      state.squadFilter = null;
      renderCurrentPage();
    });

    // Mentor squad selector updates owner dropdown on raise-a-task form
    $('task-squad').addEventListener('change', populateRaiseFormOwners);

    // Raise a task form
    $('raise-task-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      const title = $('task-title').value.trim();
      if (!title) {
        toast('Please enter a task title.', 'error');
        $('task-title').focus();
        return;
      }
      const btn = $('raise-task-submit');
      btn.disabled = true;
      try {
        const payload = {
          title,
          owner: $('task-owner').value,
          deadline: $('task-deadline').value
        };
        if (state.session.user.role === 'mentor') {
          payload.squad = $('task-squad').value;
        }
        const res = await apiCall('createTask', payload);
        if (!res.ok) {
          toast(res.error || 'Could not create task.', 'error');
          return;
        }
        $('task-title').value = '';
        $('task-deadline').value = '';
        invalidateCache();
        toast('Task added.', 'success');
        await loadDashboard(true);
      } catch (err) {
        toast(err.message || 'Could not create task.', 'error');
      } finally {
        btn.disabled = false;
      }
    });

    // File upload for .txt / .md notes
    $('notes-file').addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        $('notes-input').value = String(reader.result || '');
        toast(`Loaded ${file.name}.`, 'success');
      };
      reader.onerror = () => toast('Could not read the selected file.', 'error');
      reader.readAsText(file);
    });

    // Notes buttons
    $('analyse-notes-btn').addEventListener('click', handleAnalyseNotes);
    $('clear-notes-btn').addEventListener('click', () => {
      $('notes-input').value = '';
      $('notes-file').value = '';
      $('notes-error-card').hidden = true;
      $('notes-preview').hidden = true;
      state.notesPreview = null;
      state.notesRawText = '';
    });

    $('confirm-date-btn').addEventListener('click', () => {
      const val = $('confirmed-meeting-date').value;
      if (!val) {
        toast('Pick a valid meeting date first.', 'error');
        return;
      }
      if (state.notesPreview) {
        state.notesPreview.meeting.date = val;
        state.notesPreview.meeting.date_ambiguous = false;
        state.notesPreview.needsDateConfirmation = false;
        renderNotesPreview();
        toast('Meeting date confirmed.', 'success');
      }
    });

    $('preview-mtg-date').addEventListener('change', () => {
      if (state.notesPreview && $('preview-mtg-date').value) {
        state.notesPreview.meeting.date = $('preview-mtg-date').value;
        state.notesPreview.needsDateConfirmation = false;
        $('confirm-date-card').hidden = true;
        $('apply-notes-btn').disabled = false;
      }
    });

    $('apply-notes-btn').addEventListener('click', handleApplyNotes);
  }

  // --- Boot ---
  function init() {
    bindEvents();
    const existing = loadSession();
    if (existing) {
      state.session = existing;
      showAppShell();
    } else {
      showLoginView();
    }
  }

  init();
})();
