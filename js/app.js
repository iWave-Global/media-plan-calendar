/* Media Plan Calendar – application */
(function () {
  'use strict';
  const M = window.MPCModel;
  const X = window.MPCExcel;

  const LS_STATE = 'mpc.v1.state';
  const LS_SETTINGS = 'mpc.v1.settings';
  const LS_UI = 'mpc.v1.ui';
  const LS_SEEN = 'mpc.v1.seen';
  const LS_SESSION = 'mpc.v1.session';
  const API = (((window.MPC_CONFIG || {}).apiUrl) || '').replace(/\/+$/, '');
  const apiMode = () => !!API;
  const ACTIVITY_MAX = 300;
  const POLL_MS = 60000;

  // ------------------------------------------------------------ helpers
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const lsGet = (k, d) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { return false; } };
  const cssVar = n => getComputedStyle(document.documentElement).getPropertyValue(n).trim();
  const now = new Date();
  const TODAY = M.ymd(now.getFullYear(), now.getMonth() + 1, now.getDate());
  const THIS_MONTH = TODAY.slice(0, 7);
  const DOW = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  const ICON_LINK = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M10 14a5 5 0 0 0 7 0l3-3a5 5 0 0 0-7-7l-1 1"/><path d="M14 10a5 5 0 0 0-7 0l-3 3a5 5 0 0 0 7 7l1-1"/></svg>';
  const ICON_COPY = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15V5a2 2 0 0 1 2-2h10"/></svg>';
  const ICON_EDIT = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/></svg>';
  const BELL_SVG = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 8a6 6 0 1 1 12 0c0 7 3 9 3 9H3s3-2 3-9"/><path d="M10.3 21a1.94 1.94 0 0 0 3.4 0"/></svg>';
  const STATUS_ICON = { published: '✓', pending: '!', planned: '' };

  function addMonths(key, n) { let [y, m] = key.split('-').map(Number); m += n; while (m > 12) { m -= 12; y++; } while (m < 1) { m += 12; y--; } return `${y}-${M.pad(m)}`; }
  function monthsBetween(a, b) { const out = []; if (!a || !b || a > b) return out; let k = a; let g = 0; while (k <= b && g++ < 240) { out.push(k); k = addMonths(k, 1); } return out; }
  function fmtDate(s, withYear) {
    if (!s) return 'Unscheduled';
    const d = M.parseYmd(s);
    return `${DOW[M.mondayIndex(s)]}, ${M.pad(d.getUTCDate())} ${M.MONTHS_SHORT[d.getUTCMonth()]}${withYear ? ' ' + d.getUTCFullYear() : ''}`;
  }
  function monthOf(p) { return p.date ? M.monthKey(p.date) : (p.month || THIS_MONTH); }
  function statusLabel(id) { return (M.STATUSES.find(s => s.id === id) || {}).label || id; }
  function hostOf(url) { try { return new URL(url).hostname.replace(/^www\./, ''); } catch (e) { return url; } }
  function isUrl(s) { try { const u = new URL(s); return u.protocol === 'http:' || u.protocol === 'https:'; } catch (e) { return false; } }
  function plural(n, w) { return `${n} ${w}${n === 1 ? '' : 's'}`; }

  // ------------------------------------------------------------ state
  const defaultFilters = () => ({ q: '', from: '', to: '', channels: [], statuses: [], type: '', topic: '', link: 'any' });
  const state = {
    posts: [],
    channels: M.CHANNELS.slice(),
    changed: new Set(),
    deleted: new Set(),
    baseUpdatedAt: '',
    loadError: '',
    settings: Object.assign({ owner: '', repo: '', branch: 'main', path: 'data/posts.json', token: '', formNo: 'Form No: iG-QMSFR-MK-01-R1.0-MP', theme: '', userName: '', ghLogin: '', desktopNotify: false }, lsGet(LS_SETTINGS, {})),
    ui: Object.assign({ view: 'dashboard', layout: 'month', sort: { key: 'date', dir: 'desc' }, filters: defaultFilters() }, lsGet(LS_UI, {}), { calMonth: THIS_MONTH }),
    expanded: new Set(),
    charts: {},
    activity: [],
    saving: false,
    session: null
  };
  state.ui.filters = Object.assign(defaultFilters(), state.ui.filters || {});
  // auto-detect repo when hosted on GitHub Pages
  if (!state.settings.owner && /\.github\.io$/i.test(location.hostname)) {
    state.settings.owner = location.hostname.split('.')[0];
    const seg = location.pathname.split('/').filter(Boolean)[0];
    state.settings.repo = seg && !/\.html?$/.test(seg) ? seg : `${state.settings.owner}.github.io`;
  }

  const saveUi = () => lsSet(LS_UI, { view: state.ui.view, layout: state.ui.layout, sort: state.ui.sort, filters: state.ui.filters });
  const saveSettings = () => lsSet(LS_SETTINGS, state.settings);
  function saveLocal() {
    const ok = lsSet(LS_STATE, { posts: state.posts, activity: state.activity, changed: [...state.changed], deleted: [...state.deleted], baseUpdatedAt: state.baseUpdatedAt, savedAt: new Date().toISOString() });
    if (!ok) toast('Could not save in this browser (storage full or blocked). Download a backup.');
    if (dirtyCount() && hasGithub() && !state.saving) scheduleSync();
  }
  state.session = apiMode() ? lsGet(LS_SESSION, null) : null;
  /** true when this browser can save for the team: signed in (login service) or has a GitHub token (legacy) */
  const hasGithub = () => (apiMode() ? !!(state.session && state.session.token && state.session.user && !state.session.user.mustChange) : !!(state.settings.owner && state.settings.repo && state.settings.token));
  const dirtyCount = () => state.changed.size + state.deleted.size;

  function applyChanges(basePosts, local) {
    const map = new Map(basePosts.map(p => [p.id, p]));
    const localMap = new Map((local.posts || []).map(p => [p.id, p]));
    for (const id of local.changed || []) if (localMap.has(id)) map.set(id, localMap.get(id));
    for (const id of local.deleted || []) map.delete(id);
    return [...map.values()];
  }
  function sortPosts(list) {
    return list.slice().sort((a, b) => (a.date || monthOf(a) + '-99').localeCompare(b.date || monthOf(b) + '-99') ||
      state.channels.indexOf(a.channel) - state.channels.indexOf(b.channel) || a.title.localeCompare(b.title));
  }
  function buildDoc(posts, activity) {
    const sorted = sortPosts(posts);
    return { version: 1, updatedAt: new Date().toISOString(), channels: state.channels, months: [...new Set(sorted.map(monthOf))].sort(), posts: sorted, activity: (activity || state.activity).slice(0, ACTIVITY_MAX) };
  }

  // ------------------------------------------------------------ change history (activity log)
  const FIELD_LABELS = { title: 'Title', date: 'Date', endDate: 'End date', channel: 'Channel', type: 'Type', status: 'Status', link: 'Link', notes: 'Notes', topics: 'Topics' };
  const trunc = (v, n) => { v = String(v || ''); return v.length > n ? v.slice(0, n - 1) + '…' : v; };
  function fmtVal(f, v) {
    if (f === 'status') return statusLabel(v);
    if (f === 'date' || f === 'endDate') return v ? fmtDate(v, true) : 'none';
    if (f === 'topics') return (v || []).join(', ') || 'none';
    return trunc(v, 50) || 'none';
  }
  function diffPost(a, b) {
    const out = [];
    for (const f of Object.keys(FIELD_LABELS)) {
      const va = f === 'topics' ? (a.topics || []).join('|') : (a[f] || '');
      const vb = f === 'topics' ? (b.topics || []).join('|') : (b[f] || '');
      if (va === vb) continue;
      if (f === 'link') out.push(!a.link ? 'post link added' : !b.link ? 'post link removed' : 'post link changed');
      else if (f === 'notes') out.push('notes updated');
      else if (f === 'title') out.push(`title changed (was “${trunc(a.title, 60)}”)`);
      else out.push(`${FIELD_LABELS[f].toLowerCase()}: ${fmtVal(f, a[f])} → ${fmtVal(f, b[f])}`);
    }
    return out;
  }
  const whoAmI = () => (apiMode() ? ((state.session && state.session.user && state.session.user.name) || 'Someone') : (state.settings.userName || state.settings.ghLogin || 'Someone'));
  function buildActivity(remotePosts, local) {
    local = local || { posts: state.posts, changed: [...state.changed], deleted: [...state.deleted] };
    const rmap = new Map(remotePosts.map(p => [p.id, p]));
    const lmap = new Map(local.posts.map(p => [p.id, p]));
    const at = new Date().toISOString(), by = whoAmI(), stamp = Date.now().toString(36);
    const base = p => ({ postId: p.id, title: p.title, date: p.date || '', channel: p.channel });
    const entries = [];
    for (const id of local.changed) {
      const after = lmap.get(id); if (!after) continue;
      const before = rmap.get(id);
      const wasDeleted = !before && state.activity.some(a => (a.action === 'deleted' && a.postId === id) || (a.action === 'bulk' && (a.snapshots || []).some(sn => sn.id === id)));
      if (!before) entries.push(Object.assign({ action: wasDeleted ? 'restored' : 'added', changes: [] }, base(after)));
      else { const ch = diffPost(before, after); if (ch.length) entries.push(Object.assign({ action: 'edited', changes: ch }, base(after))); }
    }
    for (const id of local.deleted) { const before = rmap.get(id); if (before) entries.push(Object.assign({ action: 'deleted', snapshot: before }, base(before))); }
    entries.forEach((e, i) => { e.id = `a${stamp}${i}`; e.at = at; e.by = by; });
    if (entries.length > 25) {
      const c = a => entries.filter(e => e.action === a).length;
      return [{
        id: `a${stamp}b`, at, by, action: 'bulk', counts: { added: c('added'), edited: c('edited'), deleted: c('deleted') },
        titles: entries.slice(0, 15).map(e => `${e.action}: ${e.title}`),
        snapshots: entries.filter(e => e.action === 'deleted').slice(0, 150).map(e => e.snapshot)
      }];
    }
    return entries;
  }
  function relTime(iso) {
    const s = (Date.now() - new Date(iso).getTime()) / 1000;
    if (s < 60) return 'just now';
    if (s < 3600) return `${Math.floor(s / 60)} min ago`;
    if (s < 86400) return `${Math.floor(s / 3600)} h ago`;
    if (s < 172800) return 'yesterday';
    return new Date(iso).toLocaleDateString(undefined, { day: '2-digit', month: 'short', year: 'numeric' });
  }
  function activityVerb(e) {
    const t = `“${esc(trunc(e.title, 70))}”`;
    if (e.action === 'added') return `added ${t}`;
    if (e.action === 'restored') return `restored ${t}`;
    if (e.action === 'edited') return `edited ${t}`;
    if (e.action === 'deleted') return `<span class="del">deleted</span> ${t}`;
    if (e.action === 'bulk') {
      const c = e.counts || {}, parts = [];
      if (c.added) parts.push(`${c.added} added`); if (c.edited) parts.push(`${c.edited} edited`); if (c.deleted) parts.push(`<span class="del">${c.deleted} deleted</span>`);
      return `made ${(c.added || 0) + (c.edited || 0) + (c.deleted || 0)} changes (${parts.join(', ')})`;
    }
    return esc(e.action);
  }
  function activitySummary(list) {
    const by = [...new Set(list.map(e => e.by))];
    const del = list.filter(e => e.action === 'deleted').length + list.reduce((n, e) => n + ((e.counts && e.counts.deleted) || 0), 0);
    return `${by.join(', ')} made ${plural(list.length, 'change')}${del ? ` (${del} deleted)` : ''}`;
  }
  const seenAt = () => lsGet(LS_SEEN, null);
  function unseenActivity() {
    const s = seenAt(); if (!s) return [];
    const me = whoAmI();
    return state.activity.filter(e => e.at > s && e.by !== me);
  }
  function markSeen() {
    const top = state.activity[0];
    lsSet(LS_SEEN, top && top.at > new Date().toISOString() ? top.at : new Date().toISOString());
    updateBell(); $('#notice').hidden = true;
  }
  function updateBell() {
    const n = unseenActivity().length;
    const b = $('#activityCount');
    b.hidden = !n; b.textContent = n > 99 ? '99+' : String(n);
    $('#btnActivity').title = n ? `${plural(n, 'new change')} by others – view change history` : 'Change history';
  }
  function showOpenNotice() {
    if (!seenAt()) { markSeen(); return; } // first visit: start fresh, no flood
    const list = unseenActivity();
    updateBell();
    if (!list.length) return;
    const n = $('#notice');
    n.innerHTML = `<div class="notice-head"><span class="notice-title">${BELL_SVG} ${plural(list.length, 'change')} since your last visit</span>
      <span class="notice-actions"><button class="btn btn-sm btn-primary" data-act-open>View change history</button><button class="btn btn-sm btn-ghost" data-act-dismiss>Dismiss</button></span></div>
      <ul>${list.slice(0, 5).map(e => `<li class="${e.action}"><b>${esc(e.by)}</b> ${activityVerb(e)} <span class="muted">· ${relTime(e.at)}</span></li>`).join('')}</ul>
      ${list.length > 5 ? `<div class="muted">+ ${list.length - 5} more</div>` : ''}`;
    n.hidden = false;
    desktopNotify(list);
  }
  function desktopNotify(list) {
    if (!state.settings.desktopNotify || !('Notification' in window) || Notification.permission !== 'granted' || !document.hidden) return;
    try {
      const first = list[0];
      new Notification('Media Plan Calendar', { body: list.length === 1 ? `${first.by} ${first.action} “${trunc(first.title || '', 80)}”` : activitySummary(list), icon: 'assets/logo.png', tag: 'mpc-activity' });
    } catch (e) { /* ignore */ }
  }
  function openActivity() {
    renderActivity();
    $('#activityDialog').showModal();
    markSeen();
  }
  function renderActivity() {
    const seen = seenAt() || '';
    const me = whoAmI();
    const btn = $('#btnDesktop');
    const supported = 'Notification' in window;
    btn.hidden = !supported;
    if (supported) btn.textContent = state.settings.desktopNotify && Notification.permission === 'granted' ? 'Desktop alerts: on' : 'Turn on desktop alerts';
    if (!state.activity.length) {
      $('#activityBody').innerHTML = `<div class="empty">No changes recorded yet. Every time someone clicks “Save to GitHub”, their additions, edits and deletions appear here for the whole team.</div>`;
      return;
    }
    let lastDay = '', html = '';
    for (const e of state.activity) {
      const day = new Date(e.at).toLocaleDateString(undefined, { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric' });
      if (day !== lastDay) { html += `<h4 class="act-day">${esc(day)}</h4>`; lastDay = day; }
      const exists = e.postId && getPost(e.postId);
      let action = '';
      if (e.action === 'deleted' && e.snapshot && !exists) action = `<button class="btn btn-sm" data-restore="${esc(e.id)}">Restore</button>`;
      else if (e.action === 'bulk' && (e.snapshots || []).some(sn => !getPost(sn.id))) action = `<button class="btn btn-sm" data-restore="${esc(e.id)}">Restore deleted</button>`;
      else if (exists) action = `<button class="btn btn-sm btn-ghost" data-act-post="${esc(e.postId)}">Open</button>`;
      const isNew = e.at > seen && e.by !== me;
      html += `<div class="act ${e.action}${isNew ? ' new' : ''}">
        <span class="act-badge ${e.action}">${{ added: 'Added', edited: 'Edited', deleted: 'Deleted', restored: 'Restored', bulk: 'Bulk' }[e.action] || esc(e.action)}</span>
        <div class="act-main"><div><b>${esc(e.by)}</b> ${activityVerb(e)}</div>
          <div class="muted act-meta">${e.channel ? esc(e.channel) + ' · ' : ''}${e.date ? 'post date ' + fmtDate(e.date, true) + ' · ' : ''}${new Date(e.at).toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' })} (${relTime(e.at)})</div>
          ${(e.changes || []).length ? `<ul class="act-changes">${e.changes.map(c => `<li>${esc(c)}</li>`).join('')}</ul>` : ''}
          ${(e.titles || []).length ? `<ul class="act-changes">${e.titles.map(c => `<li>${esc(trunc(c, 90))}</li>`).join('')}</ul>` : ''}
        </div>
        <div class="act-side">${action}</div>
      </div>`;
    }
    $('#activityBody').innerHTML = html;
  }
  function restoreFromActivity(id) {
    if (!requireEdit()) return;
    const e = state.activity.find(a => a.id === id); if (!e) return;
    const snaps = e.action === 'bulk' ? (e.snapshots || []) : [e.snapshot];
    let n = 0;
    snaps.forEach(sn => { if (sn && !getPost(sn.id)) { upsert(JSON.parse(JSON.stringify(sn)), { silent: true }); n++; } });
    saveLocal(); renderAll(); renderActivity();
    toast(`Restored ${plural(n, 'post')}` + (hasGithub() ? ' – click “Save to GitHub” to share it.' : '.'));
  }
  async function fetchGhUser(token) {
    try {
      const r = await fetch('https://api.github.com/user', { headers: { Authorization: `Bearer ${token}`, Accept: 'application/vnd.github+json' } });
      if (!r.ok) return '';
      const j = await r.json();
      return j.name || j.login || '';
    } catch (e) { return ''; }
  }

  // live updates while the site is open
  async function pollRemote() {
    if (state.polling || state.saving || document.hidden || state.loadError) return;
    const ae = document.activeElement;
    if (ae && ae.closest && ae.closest('main') && ae.matches('input, textarea, select')) return; // don't disturb typing
    state.polling = true;
    try {
      const { doc } = await fetchShared();
      if (doc && doc.updatedAt && doc.updatedAt > (state.baseUpdatedAt || '')) {
        const known = new Set(state.activity.map(a => a.id));
        state.posts = applyChanges(doc.posts || [], { posts: state.posts, changed: [...state.changed], deleted: [...state.deleted] });
        if (Array.isArray(doc.activity)) state.activity = doc.activity;
        state.baseUpdatedAt = doc.updatedAt;
        saveLocal(); renderAll();
        if ($('#activityDialog').open) renderActivity();
        const fresh = state.activity.filter(a => !known.has(a.id) && a.by !== whoAmI());
        if (fresh.length) {
          const first = fresh[0];
          toast(fresh.length === 1 ? `${first.by} ${first.action === 'bulk' ? 'made several changes' : first.action + ' “' + trunc(first.title, 40) + '”'}` : activitySummary(fresh), 'View', openActivity);
          desktopNotify(fresh);
        }
        updateBell();
      }
    } catch (e) { /* offline – try again next time */ }
    state.polling = false;
  }

  // ------------------------------------------------------------ GitHub
  const ghBase = () => `https://api.github.com/repos/${encodeURIComponent(state.settings.owner)}/${encodeURIComponent(state.settings.repo)}`;
  const ghHeaders = (raw) => ({
    Authorization: `Bearer ${state.settings.token}`,
    Accept: raw ? 'application/vnd.github.raw+json' : 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28'
  });
  const ghPath = () => (state.settings.path || 'data/posts.json').replace(/^\/+/, '').split('/').map(encodeURIComponent).join('/');
  function b64encode(str) {
    const bytes = new TextEncoder().encode(str);
    let bin = ''; const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    return btoa(bin);
  }
  async function ghGetFile() {
    const ref = encodeURIComponent(state.settings.branch || 'main');
    const meta = await fetch(`${ghBase()}/contents/${ghPath()}?ref=${ref}&t=${Date.now()}`, { headers: ghHeaders(false), cache: 'no-store' });
    if (meta.status === 404) return { sha: null, doc: { posts: [] } };
    if (!meta.ok) throw new Error(`GitHub ${meta.status}: ${(await meta.json().catch(() => ({}))).message || meta.statusText}`);
    const info = await meta.json();
    const raw = await fetch(`${ghBase()}/contents/${ghPath()}?ref=${ref}&t=${Date.now()}`, { headers: ghHeaders(true), cache: 'no-store' });
    if (!raw.ok) throw new Error(`GitHub ${raw.status} while reading file`);
    return { sha: info.sha, doc: JSON.parse(await raw.text()) };
  }
  let syncTimer = null;
  function scheduleSync() {
    if (!hasGithub() || !dirtyCount()) return;
    clearTimeout(syncTimer);
    if (state.saving) { state.resync = true; return; }
    setSync('saving');
    syncTimer = setTimeout(() => { syncTimer = null; saveToGithub({ auto: true }); }, 900);
  }
  async function saveToGithub(opts = {}) {
    if (!hasGithub()) { apiMode() ? openLogin() : openGithub(); return; }
    if (!dirtyCount()) { if (!opts.auto) toast('Nothing to save – everything is up to date.'); setSync(); return; }
    if (state.saving) { state.resync = true; return; }
    clearTimeout(syncTimer); syncTimer = null;
    state.saving = true;
    setSync('saving');
    if (!apiMode() && !state.settings.userName && !state.settings.ghLogin) { state.settings.ghLogin = await fetchGhUser(state.settings.token); saveSettings(); }
    // snapshot what this save covers, so edits made while it is in flight are kept for the next save
    const snapChanged = new Map([...state.changed].map(id => { const p = getPost(id); return [id, p ? p.updatedAt || '' : null]; }));
    const snapDeleted = new Set(state.deleted);
    const snapPosts = state.posts.slice();
    try {
      const n = snapChanged.size + snapDeleted.size;
      let doc;
      if (apiMode()) {
        const lmap = new Map(snapPosts.map(p => [p.id, p]));
        const r = await api('/api/save', { method: 'POST', body: { upserts: [...snapChanged.keys()].map(id => lmap.get(id)).filter(Boolean), deletes: [...snapDeleted] } });
        doc = r.doc;
      } else {
        let attempt = 0;
        for (;;) {
          const { sha, doc: remote } = await ghGetFile();
          const local = { posts: snapPosts, changed: [...snapChanged.keys()], deleted: [...snapDeleted] };
          const merged = applyChanges(remote.posts || [], local);
          const newEntries = buildActivity(remote.posts || [], local);
          const candidate = buildDoc(merged, newEntries.concat(Array.isArray(remote.activity) ? remote.activity : []));
          const msg = newEntries.length === 1 && newEntries[0].title
            ? `${whoAmI()} ${newEntries[0].action} “${trunc(newEntries[0].title, 60)}”`
            : `${whoAmI()}: update media plan (${plural(n, 'change')})`;
          const res = await fetch(`${ghBase()}/contents/${ghPath()}`, {
            method: 'PUT', headers: Object.assign({ 'Content-Type': 'application/json' }, ghHeaders(false)),
            body: JSON.stringify({ message: msg, content: b64encode(JSON.stringify(candidate, null, 1)), sha: sha || undefined, branch: state.settings.branch || 'main' })
          });
          if ((res.status === 409 || res.status === 422) && attempt++ < 3) continue;
          if (!res.ok) throw new Error(`GitHub ${res.status}: ${(await res.json().catch(() => ({}))).message || res.statusText}`);
          doc = candidate;
          break;
        }
      }
      {
        // clear only what was saved and not edited again meanwhile
        for (const [id, at] of snapChanged) { const p = getPost(id); if (!p || (p.updatedAt || '') === at) state.changed.delete(id); }
        for (const id of snapDeleted) if (!getPost(id)) state.deleted.delete(id);
        state.posts = applyChanges(doc.posts, { posts: state.posts, changed: [...state.changed], deleted: [...state.deleted] });
        state.activity = doc.activity; state.baseUpdatedAt = doc.updatedAt;
        markSeen();
        saveLocal(); renderAll();
        toast(opts.auto ? `✓ Saved (${plural(n, 'change')}) – ${apiMode() ? 'the team sees it straight away' : 'visible to the team in about a minute'}` : `Saved ${plural(n, 'change')}.`);
      }
    } catch (err) {
      console.error(err);
      state.saving = false;
      setSync('error', err.message);
      toast(`Could not save: ${err.message} Your changes are kept in this browser – click the button at the top to retry.`);
      return;
    }
    state.saving = false;
    setSync();
    if (state.resync || dirtyCount()) { state.resync = false; scheduleSync(); }
  }

  // ------------------------------------------------------------ load
  async function fetchShared() {
    if (apiMode()) {
      try {
        const r = await fetch(`${API}/api/data?t=${Date.now()}`, { cache: 'no-store' });
        if (r.ok) { const doc = await r.json(); if (doc && Array.isArray(doc.posts)) return { doc, source: 'api' }; }
      } catch (e) { console.warn('Login service unreachable, using site copy', e); }
    } else if (hasGithub()) {
      try { const { doc } = await ghGetFile(); if (doc && Array.isArray(doc.posts)) return { doc, source: 'github' }; } catch (e) { console.warn('GitHub read failed, falling back to site copy', e); }
    }
    const res = await fetch(`data/posts.json?v=${Date.now()}`, { cache: 'no-store' });
    if (!res.ok) throw new Error(`data/posts.json → HTTP ${res.status}`);
    return { doc: await res.json(), source: 'site' };
  }
  async function loadData(opts = {}) {
    setSync('loading');
    const local = opts.ignoreLocal ? null : lsGet(LS_STATE, null);
    state.loadError = '';
    try {
      const { doc } = await fetchShared();
      if (Array.isArray(doc.channels) && doc.channels.length) state.channels = doc.channels;
      state.activity = Array.isArray(doc.activity) ? doc.activity : [];
      const remoteAt = doc.updatedAt || '';
      if (local && ((local.changed || []).length || (local.deleted || []).length)) {
        state.posts = applyChanges(doc.posts || [], local);
        state.changed = new Set(local.changed || []); state.deleted = new Set(local.deleted || []);
        state.baseUpdatedAt = remoteAt > (local.baseUpdatedAt || '') ? remoteAt : local.baseUpdatedAt;
      } else if (local && local.baseUpdatedAt && local.baseUpdatedAt > remoteAt && Array.isArray(local.posts)) {
        state.posts = local.posts; state.baseUpdatedAt = local.baseUpdatedAt; // site copy not rebuilt yet
        if (Array.isArray(local.activity)) state.activity = local.activity;
        state.changed.clear(); state.deleted.clear();
      } else {
        state.posts = doc.posts || []; state.baseUpdatedAt = remoteAt;
        state.changed.clear(); state.deleted.clear();
      }
    } catch (err) {
      console.warn(err);
      if (local && Array.isArray(local.posts)) {
        state.posts = local.posts; state.changed = new Set(local.changed || []); state.deleted = new Set(local.deleted || []);
        state.baseUpdatedAt = local.baseUpdatedAt || '';
        state.activity = local.activity || [];
        state.loadError = 'Could not load the shared data file, so you are seeing the copy saved in this browser.';
      } else {
        state.posts = [];
        state.loadError = location.protocol === 'file:'
          ? 'Browsers block reading data/posts.json when the page is opened as a file. Open it through GitHub Pages or a local server (e.g. run “python -m http.server” in this folder), or import your Excel workbook from the ⋯ menu.'
          : 'No data found. Import your Excel workbook from the ⋯ menu to get started.';
      }
    }
    state.posts.forEach(p => { if (!p.topics) p.topics = []; if (!p.status) p.status = 'planned'; });
    saveLocal();
    renderAll();
    handleHash();
    if (!state.loadError) showOpenNotice();
  }

  // ------------------------------------------------------------ filters
  function matches(p, skip = {}) {
    const f = state.ui.filters;
    if (!skip.period) {
      const m = monthOf(p);
      if (f.from && m < f.from) return false;
      if (f.to && m > f.to) return false;
    }
    if (!skip.channel && f.channels.length && !f.channels.includes(p.channel)) return false;
    if (!skip.status && f.statuses.length && !f.statuses.includes(p.status)) return false;
    if (f.type && p.type !== f.type) return false;
    if (f.topic && !(p.topics || []).includes(f.topic)) return false;
    if (f.link === 'has' && !p.link) return false;
    if (f.link === 'missing' && p.link) return false;
    if (f.q) {
      const q = f.q.toLowerCase();
      const hay = `${p.title} ${p.notes || ''} ${p.link || ''} ${p.type} ${p.channel} ${(p.topics || []).join(' ')}`.toLowerCase();
      if (!q.split(/\s+/).every(w => hay.includes(w))) return false;
    }
    return true;
  }
  const filtered = (skip) => state.posts.filter(p => matches(p, skip));

  function dataMonthRange() {
    const ms = state.posts.map(monthOf).sort();
    const min = ms[0] || addMonths(THIS_MONTH, -6);
    const max = [ms[ms.length - 1] || THIS_MONTH, addMonths(THIS_MONTH, 12)].sort().pop();
    return { min: min < THIS_MONTH ? min : THIS_MONTH, max };
  }
  function monthOptionsHtml(sel, allLabel) {
    const { min, max } = dataMonthRange();
    const opts = monthsBetween(min, max).reverse().map(k => `<option value="${k}"${k === sel ? ' selected' : ''}>${M.monthLabel(k, true)}</option>`).join('');
    return (allLabel ? `<option value="">${allLabel}</option>` : '') + opts;
  }

  function renderFilters() {
    const f = state.ui.filters;
    if (document.activeElement !== $('#fSearch')) $('#fSearch').value = f.q;
    $('#fFrom').innerHTML = monthOptionsHtml(f.from, 'Start');
    $('#fTo').innerHTML = monthOptionsHtml(f.to, 'End');
    // presets
    const presetNow = (() => {
      if (!f.from && !f.to) return 'all';
      if (f.from === THIS_MONTH && f.to === THIS_MONTH) return 'month';
      if (f.from === addMonths(THIS_MONTH, -2) && f.to === THIS_MONTH) return 'quarter';
      if (f.from === `${THIS_MONTH.slice(0, 4)}-01` && f.to === `${THIS_MONTH.slice(0, 4)}-12`) return 'year';
      return '';
    })();
    $$('.presets button').forEach(b => b.classList.toggle('active', b.dataset.preset === presetNow));

    const chBase = filtered({ channel: true });
    $('#fChannels').innerHTML = state.channels.map((ch, i) => {
      const n = chBase.filter(p => p.channel === ch).length;
      return `<button type="button" class="chip" data-channel="${esc(ch)}" aria-pressed="${f.channels.includes(ch)}"><span class="sw" style="background:var(--ch-${(i % 5) + 1})"></span>${esc(ch)} <span class="count">${n}</span></button>`;
    }).join('');
    const stBase = filtered({ status: true });
    $('#fStatuses').innerHTML = M.STATUSES.map(s => {
      const n = stBase.filter(p => p.status === s.id).length;
      return `<button type="button" class="chip" data-status="${s.id}" aria-pressed="${f.statuses.includes(s.id)}"><span class="st ${s.id}" style="width:14px;height:14px;border-radius:50%;display:grid;place-items:center;font-size:9px;color:#fff;font-weight:800">${STATUS_ICON[s.id]}</span>${s.label} <span class="count">${n}</span></button>`;
    }).join('');

    const types = [...new Set([...M.TYPES, ...state.posts.map(p => p.type)])].filter(Boolean);
    $('#fType').innerHTML = '<option value="">All content types</option>' + types.map(t => `<option${t === f.type ? ' selected' : ''}>${esc(t)}</option>`).join('');
    const topics = [...new Set([...M.TOPICS.map(t => t.id), ...state.posts.flatMap(p => p.topics || [])])];
    $('#fTopic').innerHTML = '<option value="">All topics</option>' + topics.map(t => `<option${t === f.topic ? ' selected' : ''}>${esc(t)}</option>`).join('');
    $('#fLink').value = f.link;
    const n = filtered().length;
    $('#resultCount').textContent = `${n} of ${state.posts.length} posts`;
    const active = f.q || f.from || f.to || f.channels.length || f.statuses.length || f.type || f.topic || f.link !== 'any';
    $('#btnClear').hidden = !active;
    const nAct = [f.q, f.from || f.to, f.channels.length, f.statuses.length, f.type, f.topic, f.link !== 'any'].filter(Boolean).length;
    $('#btnFilters').textContent = nAct ? `Filters (${nAct}) · ${n} posts` : `Filters · ${n} posts`;
  }

  function setFilters(patch, opts = {}) {
    Object.assign(state.ui.filters, patch);
    saveUi();
    renderAll(opts);
  }

  // ------------------------------------------------------------ sync pill / banner
  function setSync(mode, msg) {
    const pill = $('#syncPill');
    pill.classList.remove('ok', 'dirty', 'error');
    const n = dirtyCount();
    if (!mode && n && hasGithub() && (state.saving || syncTimer)) mode = 'saving';
    if (mode === 'loading') { $('#syncText').textContent = 'Loading…'; return; }
    if (mode === 'saving') { $('#syncText').textContent = 'Saving to GitHub…'; pill.classList.add('dirty'); return; }
    if (mode === 'error') { pill.classList.add('error'); $('#syncText').textContent = 'Save failed – retry'; pill.title = msg || ''; return; }
    if (n) {
      pill.classList.add('dirty');
      $('#syncText').textContent = hasGithub() ? `${plural(n, 'unsaved change')} · Save now` : `${plural(n, 'change')} not shared · ${apiMode() ? 'Sign in' : 'Connect GitHub'}`;
      pill.title = hasGithub() ? 'Click to save your changes for the team' : (apiMode() ? 'Sign in to save changes for the team' : 'Set up GitHub sync to share changes with your team');
    } else {
      pill.classList.add('ok');
      $('#syncText').textContent = apiMode() ? (state.session ? 'All changes saved' : 'View only · Sign in to edit') : (hasGithub() ? 'Synced with GitHub' : 'Up to date');
      pill.title = 'Shared data file is up to date';
    }
    $('#lastUpdated').textContent = state.baseUpdatedAt ? `Shared data updated ${new Date(state.baseUpdatedAt).toLocaleString()}` : '';
  }
  function renderBanner() {
    const b = $('#banner');
    if (state.loadError) {
      b.className = 'banner warn'; b.hidden = false;
      b.innerHTML = `<span>${esc(state.loadError)}</span><button class="btn btn-sm" data-action="import-excel">Import Excel…</button>`;
    } else if (dirtyCount() && !hasGithub() && !apiMode()) {
      b.className = 'banner'; b.hidden = false;
      b.innerHTML = `<span><b>Not saved to GitHub yet.</b> Your edits are only in this browser, so the team can't see them. Connect GitHub once (paste a token) and click “Save to GitHub”.</span><button class="btn btn-sm btn-primary" data-action="github">Connect GitHub</button><button class="btn btn-sm btn-ghost" data-action="export-json">Download backup</button>`;
    } else b.hidden = true;
  }

  // ------------------------------------------------------------ rendering
  function renderAll(opts = {}) {
    $('#tooltip').hidden = true;
    document.body.classList.toggle('view-calendar', state.ui.view === 'calendar');
    $$('.tab').forEach(t => t.setAttribute('aria-selected', String(t.dataset.view === state.ui.view)));
    $$('.view').forEach(v => { v.hidden = v.id !== `view-${state.ui.view}`; });
    $('#formNoLabel').textContent = state.settings.formNo.replace(/^Form No:\s*/i, '');
    if (!opts.keepFilters) renderFilters(); else $('#resultCount').textContent = `${filtered().length} of ${state.posts.length} posts`;
    if (state.ui.view === 'dashboard') renderDashboard();
    if (state.ui.view === 'calendar') renderCalendar();
    if (state.ui.view === 'list') renderList();
    setSync(); renderBanner();
  }

  function postChip(p, opts = {}) {
    const ci = state.channels.indexOf(p.channel);
    const cls = ['post', p.status];
    if (opts.span) cls.push('span');
    return `<div class="${cls.join(' ')}" draggable="true" data-id="${esc(p.id)}" style="--c:var(--ch-${(Math.max(ci, 0) % 5) + 1})" tabindex="0" role="button" aria-label="${esc(p.title)} – ${esc(p.channel)}, ${statusLabel(p.status)}">
      <span class="st ${p.status}" aria-hidden="true">${STATUS_ICON[p.status]}</span>
      <span class="tx">${esc(p.title)}</span>
      ${p.link ? `<a class="lk" href="${esc(p.link)}" target="_blank" rel="noopener" title="Open post" data-stop>${ICON_LINK}</a>` : ''}
    </div>`;
  }

  // ---------- dashboard
  function chartTheme() {
    if (!window.Chart) return;
    Chart.defaults.font.family = getComputedStyle(document.body).fontFamily;
    Chart.defaults.font.size = 12;
    Chart.defaults.color = cssVar('--ink-2');
    Chart.defaults.borderColor = cssVar('--grid');
  }
  function makeChart(id, config) {
    if (state.charts[id]) state.charts[id].destroy();
    const el = document.getElementById(id);
    if (!window.Chart || !el) return;
    state.charts[id] = new Chart(el, config);
  }
  const tooltipStyle = () => ({
    backgroundColor: cssVar('--surface'), titleColor: cssVar('--ink'), bodyColor: cssVar('--ink-2'), footerColor: cssVar('--ink'),
    borderColor: cssVar('--line-strong'), borderWidth: 1, padding: 10, boxPadding: 4, usePointStyle: true, cornerRadius: 8
  });

  function renderDashboard() {
    const list = filtered();
    const pub = list.filter(p => p.status === 'published');
    const pen = list.filter(p => p.status === 'pending');
    const pla = list.filter(p => p.status === 'planned');
    const overdue = pen.filter(p => p.date && p.date < TODAY);
    const noLink = pub.filter(p => !p.link);
    const months = [...new Set(list.map(monthOf))];
    const pct = n => (list.length ? Math.round((n / list.length) * 100) : 0);
    const upcoming30 = pla.filter(p => p.date && p.date >= TODAY && p.date <= M.addDays(TODAY, 30)).length;
    $('#kpis').innerHTML = `
      <div class="kpi"><div class="kpi-label">Total posts</div><div class="kpi-value">${list.length}</div>
        <div class="kpi-sub">${plural(months.length, 'month')} · ${months.length ? (list.length / months.length).toFixed(1) : 0} per month</div>
        <div class="kpi-bar" aria-hidden="true"><span style="width:${pct(pub.length)}%;background:var(--st-published)"></span><span style="width:${pct(pen.length)}%;background:var(--st-pending)"></span><span style="width:${pct(pla.length)}%;background:var(--st-planned)"></span></div></div>
      <button class="kpi" data-kpi="published"><div class="kpi-label"><span class="st published" style="width:14px;height:14px;border-radius:50%;display:grid;place-items:center;font-size:9px;color:#fff">✓</span>Published</div><div class="kpi-value">${pub.length}</div><div class="kpi-sub">${pct(pub.length)}% of posts</div></button>
      <button class="kpi" data-kpi="pending"><div class="kpi-label"><span class="st pending" style="width:14px;height:14px;border-radius:50%;display:grid;place-items:center;font-size:9px;color:#fff">!</span>Pending</div><div class="kpi-value">${pen.length}</div><div class="kpi-sub">${overdue.length} past their date</div></button>
      <button class="kpi" data-kpi="planned"><div class="kpi-label"><span class="st planned" style="width:14px;height:14px;border-radius:50%;display:inline-block"></span>Planned</div><div class="kpi-value">${pla.length}</div><div class="kpi-sub">${upcoming30} in the next 30 days</div></button>
      <button class="kpi" data-kpi="nolink"><div class="kpi-label">${ICON_LINK} Published without link</div><div class="kpi-value">${noLink.length}</div><div class="kpi-sub">Add the post URL to track them</div></button>`;

    // month axis
    const f = state.ui.filters;
    const ms = list.map(monthOf).sort();
    const from = f.from || ms[0] || THIS_MONTH, to = f.to || ms[ms.length - 1] || THIS_MONTH;
    const axis = monthsBetween(from, to);
    const labels = axis.map(k => M.monthLabel(k, true));
    chartTheme();
    const surface = cssVar('--surface');
    const barBase = { borderRadius: 3, borderSkipped: false, borderWidth: 1, borderColor: surface, maxBarThickness: 38 };
    const stacked = (title) => ({
      responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { display: false },
        tooltip: Object.assign(tooltipStyle(), { callbacks: { footer: items => `Total: ${items.reduce((s, i) => s + i.parsed.y, 0)}` }, filter: i => i.parsed.y > 0 })
      },
      scales: {
        x: { stacked: true, grid: { display: false }, ticks: { maxRotation: 0, autoSkip: true } },
        y: { stacked: true, beginAtZero: true, ticks: { precision: 0 }, grid: { color: cssVar('--grid') }, border: { display: false }, title: { display: false, text: title } }
      }
    });

    const chDatasets = state.channels.map((ch, i) => Object.assign({
      label: ch, backgroundColor: cssVar(`--ch-${(i % 5) + 1}`),
      data: axis.map(k => list.filter(p => p.channel === ch && monthOf(p) === k).length)
    }, barBase)).filter(d => d.data.some(v => v));
    $('#legendChannels').innerHTML = chDatasets.map(d => `<span><i style="background:${d.backgroundColor}"></i>${esc(d.label)}</span>`).join('');
    makeChart('chartMonthly', {
      type: 'bar', data: { labels, datasets: chDatasets },
      options: Object.assign(stacked('Posts'), {
        onClick: (e, els) => { if (els.length) { state.ui.calMonth = axis[els[0].index]; switchView('calendar'); } },
        onHover: (e, els) => { e.native.target.style.cursor = els.length ? 'pointer' : 'default'; }
      })
    });

    const stColors = { published: cssVar('--st-published'), pending: cssVar('--st-pending'), planned: cssVar('--st-planned') };
    const stDatasets = M.STATUSES.map(s => Object.assign({ label: s.label, backgroundColor: stColors[s.id], data: axis.map(k => list.filter(p => p.status === s.id && monthOf(p) === k).length) }, barBase));
    $('#legendStatus').innerHTML = M.STATUSES.map(s => `<span><i style="background:${stColors[s.id]}"></i>${s.label}</span>`).join('');
    makeChart('chartStatus', { type: 'bar', data: { labels, datasets: stDatasets }, options: stacked('Posts') });

    const hbar = (id, counts, onPick) => {
      const entries = Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, 10);
      makeChart(id, {
        type: 'bar',
        data: { labels: entries.map(e => e[0]), datasets: [{ label: 'Posts', data: entries.map(e => e[1]), backgroundColor: cssVar('--ch-1'), borderRadius: 3, borderSkipped: 'start', maxBarThickness: 18 }] },
        options: {
          indexAxis: 'y', responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
          plugins: { legend: { display: false }, tooltip: tooltipStyle() },
          scales: { x: { beginAtZero: true, ticks: { precision: 0 }, grid: { color: cssVar('--grid') }, border: { display: false } }, y: { grid: { display: false }, ticks: { autoSkip: false } } },
          onClick: (e, els) => { if (els.length) onPick(entries[els[0].index][0]); },
          onHover: (e, els) => { e.native.target.style.cursor = els.length ? 'pointer' : 'default'; }
        }
      });
    };
    const tc = {}; list.forEach(p => { tc[p.type] = (tc[p.type] || 0) + 1; });
    hbar('chartTypes', tc, t => setFilters({ type: state.ui.filters.type === t ? '' : t }));
    const tp = {}; list.forEach(p => (p.topics || []).forEach(t => { tp[t] = (tp[t] || 0) + 1; }));
    hbar('chartTopics', tp, t => setFilters({ topic: state.ui.filters.topic === t ? '' : t }));

    // attention
    const row = p => `<div class="row-item" data-open="${esc(p.id)}"><span class="d">${p.date ? fmtDate(p.date).slice(5) : '—'}</span><span class="t" title="${esc(p.title)}">${esc(p.title)}</span><span class="badge ${p.status}">${statusLabel(p.status)}</span></div>`;
    const od = overdue.slice().sort((a, b) => b.date.localeCompare(a.date));
    const nl = noLink.slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
    $('#attention').innerHTML =
      `<h4><span>Pending, date passed</span><span>${od.length}</span></h4>` + (od.slice(0, 8).map(row).join('') || '<div class="empty">Nothing overdue 🎉</div>') +
      `<h4><span>Published without a link</span><span>${nl.length}</span></h4>` + (nl.slice(0, 8).map(row).join('') || '<div class="empty">Every published post has a link</div>') +
      (nl.length > 8 ? `<button class="btn-link" data-kpi="nolink">See all ${nl.length} →</button>` : '');

    // upcoming
    const up = filtered({ period: true }).filter(p => p.date && p.date >= TODAY && p.date <= M.addDays(TODAY, 13));
    const byDay = {};
    up.forEach(p => (byDay[p.date] = byDay[p.date] || []).push(p));
    const days = Object.keys(byDay).sort();
    $('#upcoming').innerHTML = days.length ? days.map(d => `<div class="up-day${d === TODAY ? ' today' : ''}"><h5>${d === TODAY ? 'Today · ' : ''}${fmtDate(d, true)}</h5><div class="stack" style="display:flex;flex-direction:column;gap:4px">${byDay[d].map(p => postChip(p)).join('')}</div></div>`).join('')
      : `<div class="empty" style="grid-column:1/-1">Nothing scheduled for the next 14 days. <button class="btn-link" data-new="${TODAY}">Plan a post →</button></div>`;
  }

  // ---------- calendar
  function renderCalendar() {
    const key = state.ui.calMonth;
    $('#calTitle').textContent = M.monthLabel(key);
    $$('.seg [data-layout]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.layout === state.ui.layout)));
    $('#view-calendar').classList.toggle('layout-planner', state.ui.layout === 'planner');
    const grid = M.monthGrid(key);
    const first = grid[0][0], last = grid[grid.length - 1][6];
    const list = filtered({ period: true });
    const dayMap = {};
    for (const p of list) {
      if (!p.date) continue;
      const end = p.endDate && p.endDate > p.date ? p.endDate : p.date;
      if (end < first || p.date > last) continue;
      let d = p.date < first ? first : p.date, g = 0;
      while (d <= end && d <= last && g++ < 62) { (dayMap[d] = dayMap[d] || []).push({ p, span: d !== p.date }); d = M.addDays(d, 1); }
    }
    const order = (a, b) => state.channels.indexOf(a.p.channel) - state.channels.indexOf(b.p.channel) || a.p.title.localeCompare(b.p.title);
    const inMonth = list.filter(p => p.date && M.monthKey(p.date) === key);
    $('#calStats').innerHTML = M.STATUSES.map(s => `<span class="badge ${s.id}">${STATUS_ICON[s.id] || '○'} ${inMonth.filter(p => p.status === s.id).length} ${s.label.toLowerCase()}</span>`).join('') +
      `<span class="badge planned">${plural(inMonth.length, 'post')}</span>`;

    let html = '';
    if (state.ui.layout === 'month') {
      html += `<div class="month"><div class="month-head">${DOW.map(d => `<div>${d}</div>`).join('')}</div>`;
      grid.forEach(week => {
        html += '<div class="month-week">';
        week.forEach((d, i) => {
          const items = (dayMap[d] || []).sort(order);
          const out = M.monthKey(d) !== key;
          const limit = state.expanded.has(d) ? 99 : 4;
          html += `<div class="day${out ? ' out' : ''}${i > 4 ? ' weekend' : ''}${d === TODAY ? ' today' : ''}" data-date="${d}">
            <div class="day-top"><span class="dnum">${Number(d.slice(8))}</span><button class="add-btn" data-new="${d}" title="Add post on ${fmtDate(d)}" aria-label="Add post on ${fmtDate(d)}">+</button></div>
            ${items.slice(0, limit).map(it => postChip(it.p, { span: it.span })).join('')}
            ${items.length > limit ? `<button class="more" data-expand="${d}">+${items.length - limit} more</button>` : ''}
            ${state.expanded.has(d) && items.length > 4 ? `<button class="more" data-expand="${d}">Show less</button>` : ''}
          </div>`;
        });
        html += '</div>';
      });
      html += '</div>';
    } else {
      html += `<div class="planner-wrap"><table class="planner"><colgroup><col style="width:78px"><col style="width:118px">${'<col>'.repeat(7)}</colgroup><thead><tr><th colspan="2">${M.MONTHS_SHORT[Number(key.slice(5)) - 1].toUpperCase()}</th>${M.WEEKDAYS.map(d => `<th>${d}</th>`).join('')}</tr></thead><tbody>`;
      grid.forEach((week, wi) => {
        html += `<tr class="sep"><td colspan="9"></td></tr>`;
        html += `<tr class="dnr"><td class="wk" rowspan="${state.channels.length + 1}">Week ${wi + 1}</td><td></td>${week.map(d => `<td class="${M.monthKey(d) !== key ? 'out' : ''}">${Number(d.slice(8))}</td>`).join('')}</tr>`;
        state.channels.forEach((ch, ci) => {
          html += `<tr><td class="chl"><i style="background:var(--ch-${(ci % 5) + 1})"></i>${esc(ch)}</td>`;
          week.forEach(d => {
            const items = (dayMap[d] || []).filter(it => it.p.channel === ch).sort(order);
            const out = M.monthKey(d) !== key;
            html += `<td class="pcell${out ? ' out' : ''}" data-date="${d}" data-channel="${esc(ch)}"><div class="stack">${items.map(it => postChip(it.p, { span: it.span })).join('')}</div><button class="add-btn" data-new="${d}" data-new-channel="${esc(ch)}" title="Add ${esc(ch)} on ${fmtDate(d)}">+</button></td>`;
          });
          html += '</tr>';
        });
      });
      html += '</tbody></table></div>';
    }
    const backlog = list.filter(p => !p.date && monthOf(p) === key);
    if (backlog.length) {
      html += `<div class="card" style="margin-top:12px"><header class="card-head"><div><h2>Unscheduled ideas for ${M.monthLabel(key)}</h2><p class="card-sub">Drag one onto a day to schedule it</p></div></header><div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:6px">${backlog.map(p => postChip(p)).join('')}</div></div>`;
    }
    $('#calendar').innerHTML = html;
  }

  // ---------- list
  function renderList() {
    const { key, dir } = state.ui.sort;
    const mul = dir === 'asc' ? 1 : -1;
    const statusOrder = { pending: 0, planned: 1, published: 2 };
    const cmp = {
      date: (a, b) => (a.date || monthOf(a) + '-99').localeCompare(b.date || monthOf(b) + '-99'),
      channel: (a, b) => state.channels.indexOf(a.channel) - state.channels.indexOf(b.channel),
      type: (a, b) => a.type.localeCompare(b.type),
      title: (a, b) => a.title.localeCompare(b.title),
      status: (a, b) => statusOrder[a.status] - statusOrder[b.status]
    }[key];
    const list = filtered().sort((a, b) => mul * cmp(a, b) || (a.date || '').localeCompare(b.date || ''));
    $$('#postsTable th[data-sort]').forEach(th => { if (th.dataset.sort === key) th.dataset.dir = dir; else delete th.dataset.dir; });
    let lastMonth = null, html = '';
    for (const p of list) {
      if (key === 'date') {
        const m = monthOf(p);
        if (m !== lastMonth) { lastMonth = m; const n = list.filter(x => monthOf(x) === m).length; html += `<tr class="month-row"><td colspan="7">${M.monthLabel(m)} · ${plural(n, 'post')}</td></tr>`; }
      }
      const ci = Math.max(state.channels.indexOf(p.channel), 0);
      html += `<tr data-id="${esc(p.id)}">
        <td class="td-date">${p.date ? fmtDate(p.date) : '<span class="muted">Unscheduled</span>'}<small>${p.date ? p.date.slice(0, 4) : M.monthLabel(monthOf(p), true)}${p.endDate ? ' → ' + fmtDate(p.endDate).slice(5) : ''}</small></td>
        <td><span class="ch-tag"><i style="background:var(--ch-${(ci % 5) + 1})"></i>${esc(p.channel)}</span></td>
        <td>${esc(p.type)}</td>
        <td class="td-title"><div>${esc(p.title)}</div>${(p.topics || []).length ? `<div class="topics">${p.topics.map(t => `<span>${esc(t)}</span>`).join('')}</div>` : ''}${p.notes ? `<div class="notes">${esc(p.notes)}</div>` : ''}</td>
        <td><select class="status-select ${p.status}" data-status-for="${esc(p.id)}" aria-label="Status">${M.STATUSES.map(s => `<option value="${s.id}"${s.id === p.status ? ' selected' : ''}>${s.label}</option>`).join('')}</select></td>
        <td class="link-cell">${p.link
          ? `<a href="${esc(p.link)}" target="_blank" rel="noopener" title="${esc(p.link)}">${ICON_LINK}${esc(hostOf(p.link))} ↗</a><button class="icon-btn" data-copy="${esc(p.link)}" title="Copy link">${ICON_COPY}</button>`
          : `<button class="add-link" data-addlink="${esc(p.id)}">+ Add link</button>`}</td>
        <td><button class="icon-btn btn btn-icon btn-ghost" data-open="${esc(p.id)}" title="Edit">${ICON_EDIT}</button></td>
      </tr>`;
    }
    $('#postsTable tbody').innerHTML = html;
    $('#listEmpty').hidden = list.length > 0;
  }

  function switchView(v) {
    state.ui.view = v; saveUi(); renderAll(); window.scrollTo({ top: 0 });
  }

  // ------------------------------------------------------------ mutations
  function upsert(p, opts = {}) {
    p.updatedAt = new Date().toISOString();
    p.month = p.date ? M.monthKey(p.date) : (p.month || state.ui.calMonth);
    const i = state.posts.findIndex(x => x.id === p.id);
    if (i >= 0) state.posts[i] = p; else state.posts.push(p);
    state.changed.add(p.id); state.deleted.delete(p.id);
    if (!opts.silent) { saveLocal(); renderAll(); }
  }
  function removePost(id) {
    const i = state.posts.findIndex(x => x.id === id);
    if (i < 0) return null;
    const [p] = state.posts.splice(i, 1);
    state.changed.delete(id); state.deleted.add(id);
    saveLocal(); renderAll();
    return p;
  }
  const getPost = id => state.posts.find(p => p.id === id);

  function movePost(id, date, channel) {
    if (!requireEdit()) return;
    const p = getPost(id); if (!p) return;
    const before = JSON.parse(JSON.stringify(p));
    if (p.date === date && (!channel || channel === p.channel)) return;
    const copy = Object.assign({}, p);
    if (copy.date && copy.endDate) {
      const span = Math.round((M.parseYmd(copy.endDate) - M.parseYmd(copy.date)) / 86400000);
      copy.endDate = M.addDays(date, span);
    }
    copy.date = date;
    if (channel) { copy.channel = channel; copy.type = copy.type === M.inferType(p.title, p.channel) ? M.inferType(p.title, channel) : copy.type; }
    upsert(copy);
    toast(`Moved to ${fmtDate(date, true)}${channel && channel !== p.channel ? ' · ' + channel : ''}`, 'Undo', () => upsert(before));
  }

  // ------------------------------------------------------------ editor
  let editing = null;
  function openEditor(p, defaults = {}) {
    const isNew = !p;
    editing = p ? JSON.parse(JSON.stringify(p)) : Object.assign({ id: M.newId(), date: defaults.date || '', endDate: '', channel: defaults.channel || state.channels[0], title: '', type: '', topics: [], status: 'planned', link: '', notes: '', month: defaults.month || state.ui.calMonth }, defaults);
    editing._isNew = isNew;
    const form = $('#postForm');
    $('#postDialogTitle').textContent = isNew ? 'New post' : 'Edit post';
    form.title.value = editing.title;
    form.date.value = editing.date || '';
    form.endDate.value = editing.endDate || '';
    form.channel.innerHTML = state.channels.map(c => `<option${c === editing.channel ? ' selected' : ''}>${esc(c)}</option>`).join('');
    const types = [...new Set([...M.TYPES, editing.type].filter(Boolean))];
    form.type.innerHTML = `<option value="">Auto-detect</option>` + types.map(t => `<option${t === editing.type ? ' selected' : ''}>${esc(t)}</option>`).join('');
    form.link.value = editing.link || '';
    form.notes.value = editing.notes || '';
    renderStatusSeg(); renderTopicChips(); updateLinkHint();
    $('#btnDelete').hidden = isNew; $('#btnDuplicate').hidden = isNew; $('#btnShare').hidden = isNew; $('#btnSwitchBulk').hidden = !isNew;
    $('#btnSave').textContent = hasGithub() ? 'Save' : 'Save (this browser)';
    $('#postDialog').showModal();
    setTimeout(() => (isNew ? form.title : form.link).focus(), 30);
    if (!isNew && location.hash !== `#post=${p.id}`) history.replaceState(null, '', `#post=${p.id}`);
  }
  function renderStatusSeg() {
    $('#statusSeg').innerHTML = M.STATUSES.map(s => `<button type="button" class="${s.id}" data-set-status="${s.id}" aria-pressed="${editing.status === s.id}"><span class="st ${s.id}" style="width:14px;height:14px;border-radius:50%;display:inline-grid;place-items:center;font-size:9px;color:#fff;font-weight:800">${STATUS_ICON[s.id]}</span>${s.label}</button>`).join('');
  }
  function renderTopicChips() {
    const all = [...new Set([...M.TOPICS.map(t => t.id), ...(editing.topics || [])])];
    $('#topicChips').innerHTML = all.map(t => `<button type="button" class="chip" data-topic="${esc(t)}" aria-pressed="${(editing.topics || []).includes(t)}">${esc(t)}</button>`).join('') +
      `<button type="button" class="chip" data-autotopic title="Detect topics from the title">✨ Auto-tag</button>`;
  }
  function updateLinkHint() {
    const v = $('#postForm').link.value.trim();
    const hint = $('#linkHint');
    $('#btnOpenLink').disabled = !isUrl(v);
    if (!v) { hint.innerHTML = 'Paste the LinkedIn / YouTube / blog URL once the post is live.'; return; }
    if (!isUrl(v)) { hint.innerHTML = '<span style="color:var(--st-pending)">Enter a full URL starting with https://</span>'; return; }
    hint.innerHTML = `Links to <b>${esc(hostOf(v))}</b>` + (editing.status !== 'published' ? ' · <button type="button" class="btn-link" data-mark-published>Mark as published</button>' : '');
  }
  function closeEditor() {
    $('#postDialog').close();
  }
  $('#postDialog').addEventListener('close', () => { editing = null; if (location.hash.startsWith('#post=')) history.replaceState(null, '', location.pathname + location.search); });

  $('#postForm').addEventListener('submit', e => {
    e.preventDefault();
    if (!requireEdit()) return;
    const f = e.target;
    const title = M.cleanTitle(f.title.value);
    if (!title) { f.title.focus(); return; }
    const link = f.link.value.trim();
    if (link && !isUrl(link)) { f.link.focus(); toast('Post link must be a full URL (https://…)'); return; }
    const p = Object.assign({}, editing);
    const wasNew = p._isNew; delete p._isNew;
    p.title = title;
    p.date = f.date.value || '';
    p.endDate = f.endDate.value && p.date && f.endDate.value > p.date ? f.endDate.value : '';
    p.channel = f.channel.value;
    p.type = f.type.value || M.inferType(title, p.channel);
    p.link = link;
    p.notes = f.notes.value.trim();
    if (!p.topics || !p.topics.length) p.topics = M.inferTopics(title);
    upsert(p);
    closeEditor();
    toast((wasNew ? `Added “${title.slice(0, 40)}${title.length > 40 ? '…' : ''}”` : 'Saved') + (hasGithub() ? ' – saving to GitHub…' : ' in this browser – connect GitHub to share'));
  });
  $('#postForm').addEventListener('click', e => {
    const t = e.target.closest('button');
    if (!t || !editing) return;
    if (t.dataset.setStatus) { editing.status = t.dataset.setStatus; renderStatusSeg(); updateLinkHint(); }
    else if (t.hasAttribute('data-mark-published')) { editing.status = 'published'; renderStatusSeg(); updateLinkHint(); }
    else if (t.dataset.topic) { const s = new Set(editing.topics || []); s.has(t.dataset.topic) ? s.delete(t.dataset.topic) : s.add(t.dataset.topic); editing.topics = [...s]; renderTopicChips(); }
    else if (t.hasAttribute('data-autotopic')) { editing.topics = M.inferTopics($('#postForm').title.value); renderTopicChips(); }
  });
  $('#postForm').link.addEventListener('input', updateLinkHint);
  $('#btnOpenLink').addEventListener('click', () => { const v = $('#postForm').link.value.trim(); if (isUrl(v)) window.open(v, '_blank', 'noopener'); });
  $('#btnDelete').addEventListener('click', () => {
    if (!requireEdit()) return;
    const id = editing.id; closeEditor();
    const p = removePost(id);
    if (p) toast('Post deleted', 'Undo', () => { state.posts.push(p); state.deleted.delete(p.id); state.changed.add(p.id); saveLocal(); renderAll(); });
  });
  $('#btnDuplicate').addEventListener('click', () => {
    const src = Object.assign({}, editing); closeEditor();
    openEditor(null, { date: src.date, endDate: src.endDate, channel: src.channel, title: src.title, type: src.type, topics: src.topics, notes: src.notes, status: 'planned', link: '' });
  });
  $('#btnShare').addEventListener('click', () => copyText(`${location.origin}${location.pathname}#post=${editing.id}`, 'Share link copied'));


  // ------------------------------------------------------------ bulk add (several posts at once)
  function parseLooseDate(v) {
    v = String(v || '').trim(); if (!v) return '';
    let m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return M.ymd(+m[1], +m[2], +m[3]);
    m = v.match(/^(\d{1,2})[\/\-. ](\d{1,2})[\/\-. ](\d{2,4})$/); if (m) { let y = +m[3]; if (y < 100) y += 2000; return M.ymd(y, +m[2], +m[1]); } // dd-mm-yyyy
    m = v.match(/^(\d{1,2})[\s\-]([A-Za-z]{3,})[\s\-,]*(\d{2,4})$/);
    if (m) { const mi = M.MONTHS_SHORT.findIndex(x => x.toLowerCase() === m[2].slice(0, 3).toLowerCase()); if (mi >= 0) { let y = +m[3]; if (y < 100) y += 2000; return M.ymd(y, mi + 1, +m[1]); } }
    return '';
  }
  function bulkRowHtml(r = {}) {
    return `<tr>
      <td class="rn"></td>
      <td><input type="date" data-f="date" value="${esc(r.date || '')}" aria-label="Date"></td>
      <td><select data-f="channel" aria-label="Channel">${state.channels.map(c => `<option${c === r.channel ? ' selected' : ''}>${esc(c)}</option>`).join('')}</select></td>
      <td><input type="text" data-f="title" value="${esc(r.title || '')}" placeholder="Post title / content" aria-label="Title"></td>
      <td><select data-f="status" aria-label="Status">${M.STATUSES.map(st => `<option value="${st.id}"${st.id === (r.status || 'planned') ? ' selected' : ''}>${st.label}</option>`).join('')}</select></td>
      <td><input type="url" data-f="link" value="${esc(r.link || '')}" placeholder="https://… (optional)" aria-label="Post link"></td>
      <td><button type="button" class="btn btn-icon btn-ghost" data-bulk-del title="Remove row" aria-label="Remove row">✕</button></td>
    </tr>`;
  }
  function bulkRows() { return $$('#bulkTable tbody tr'); }
  function bulkRead(tr) { const o = {}; tr.querySelectorAll('[data-f]').forEach(el => { o[el.dataset.f] = el.value.trim(); }); return o; }
  function bulkAddRows(n, data) {
    const tb = $('#bulkTable tbody');
    const rows = bulkRows(); const last = rows.length ? bulkRead(rows[rows.length - 1]) : null;
    for (let i = 0; i < n; i++) {
      const d = (data && data[i]) || { date: last ? last.date : (state.ui.view === 'calendar' && state.ui.calMonth !== THIS_MONTH ? `${state.ui.calMonth}-01` : TODAY), channel: last ? last.channel : state.channels[0], status: last ? last.status : 'planned' };
      tb.insertAdjacentHTML('beforeend', bulkRowHtml(d));
    }
    bulkUpdate();
  }
  function bulkUpdate() {
    const rows = bulkRows();
    rows.forEach((tr, i) => { tr.querySelector('.rn').textContent = i + 1; });
    const ready = rows.filter(tr => bulkRead(tr).title).length;
    $('#bulkInfo').textContent = ready ? `${plural(ready, 'post')} ready to save` : 'Fill in at least one title';
    $('#btnBulkSave').disabled = !ready;
    $('#btnBulkSave').textContent = ready ? `Save ${plural(ready, 'post')}` : 'Save';
  }
  function openBulk(prefill) {
    $('#bulkTable tbody').innerHTML = '';
    $('#bulkDefChannel').innerHTML = `<option value="">—</option>` + state.channels.map(c => `<option>${esc(c)}</option>`).join('');
    $('#bulkDefStatus').innerHTML = `<option value="">—</option>` + M.STATUSES.map(st => `<option value="${st.id}">${st.label}</option>`).join('');
    $('#bulkDefDate').value = '';
    bulkAddRows(prefill && prefill.length ? prefill.length : 5, prefill);
    $('#bulkHint').hidden = hasGithub();
    $('#bulkDialog').showModal();
    setTimeout(() => { const t = bulkRows()[0]; if (t) t.querySelector('[data-f=title]').focus(); }, 30);
  }
  $('#bulkTable').addEventListener('input', bulkUpdate);
  $('#bulkTable').addEventListener('click', e => {
    if (e.target.closest('[data-bulk-del]')) { const tr = e.target.closest('tr'); tr.remove(); if (!bulkRows().length) bulkAddRows(1); bulkUpdate(); }
  });
  $('#bulkTable').addEventListener('keydown', e => {
    // Enter in the last row's title/link adds a new row
    if (e.key === 'Enter' && e.target.matches('input[type=text], input[type=url]')) {
      e.preventDefault();
      const tr = e.target.closest('tr'); const rows = bulkRows();
      if (tr === rows[rows.length - 1]) bulkAddRows(1);
      const next = tr.nextElementSibling; if (next) next.querySelector('[data-f=title]').focus();
    }
  });
  // paste several lines (e.g. copied from Excel): one post per line; tab-separated columns Date · Channel · Title · Status · Link
  $('#bulkTable').addEventListener('paste', e => {
    const text = (e.clipboardData || window.clipboardData).getData('text');
    if (!text || !/[\r\n\t]/.test(text.trim())) return;
    e.preventDefault();
    const lines = text.replace(/\r/g, '').split('\n').filter(l => l.trim());
    const startTr = e.target.closest('tr');
    let rows = bulkRows(); let idx = rows.indexOf(startTr);
    lines.forEach(line => {
      const cols = line.split('\t').map(c => c.trim());
      const r = {};
      if (cols.length === 1) r.title = cols[0];
      else {
        cols.forEach(c => {
          if (!c) return;
          const d = parseLooseDate(c);
          if (d && !r.date) { r.date = d; return; }
          if (isUrl(c) && !r.link) { r.link = c; return; }
          const ch = M.normalizeChannel(c); if (ch && !r.channel && c.length < 25) { r.channel = ch; return; }
          const st = M.STATUSES.find(x => x.label.toLowerCase() === c.toLowerCase() || x.id === c.toLowerCase()); if (st && !r.status) { r.status = st.id; return; }
          r.title = r.title ? `${r.title} ${c}` : c;
        });
      }
      rows = bulkRows();
      if (idx >= rows.length) bulkAddRows(1);
      const tr = bulkRows()[idx];
      Object.entries(r).forEach(([k, v]) => { const el = tr.querySelector(`[data-f="${k}"]`); if (el) el.value = v; });
      idx++;
    });
    bulkUpdate();
    toast(`Pasted ${plural(lines.length, 'row')}`);
  });
  $('#btnBulkAdd1').addEventListener('click', () => bulkAddRows(1));
  $('#btnBulkAdd5').addEventListener('click', () => bulkAddRows(5));
  $('#btnBulkApply').addEventListener('click', () => {
    const d = $('#bulkDefDate').value, c = $('#bulkDefChannel').value, st = $('#bulkDefStatus').value;
    bulkRows().forEach(tr => {
      if (d) tr.querySelector('[data-f=date]').value = d;
      if (c) tr.querySelector('[data-f=channel]').value = c;
      if (st) tr.querySelector('[data-f=status]').value = st;
    });
    bulkUpdate(); toast('Applied to all rows');
  });
  $('#bulkForm').addEventListener('submit', e => {
    e.preventDefault();
    if (!requireEdit()) return;
    const rows = bulkRows().map(bulkRead).filter(r => r.title);
    const bad = rows.find(r => r.link && !isUrl(r.link));
    if (bad) { toast(`Link for “${trunc(bad.title, 30)}” must start with https://`); return; }
    if (!rows.length) return;
    rows.forEach(r => {
      const title = M.cleanTitle(r.title);
      upsert({ id: M.newId(), date: r.date || '', endDate: '', channel: r.channel || state.channels[0], title, type: M.inferType(title, r.channel), topics: M.inferTopics(title), status: r.status || 'planned', link: r.link || '', notes: '', month: r.date ? M.monthKey(r.date) : state.ui.calMonth }, { silent: true });
    });
    saveLocal(); renderAll();
    $('#bulkDialog').close();
    toast(`Added ${plural(rows.length, 'post')}` + (hasGithub() ? ' – saving to GitHub…' : ''));
  });

  // ------------------------------------------------------------ export
  function openExport() {
    const f = state.ui.filters;
    let from = f.from, to = f.to;
    if (state.ui.view === 'calendar' || (!from && !to)) { from = to = state.ui.view === 'calendar' ? state.ui.calMonth : THIS_MONTH; }
    from = from || to; to = to || from;
    const form = $('#exportForm');
    form.from.innerHTML = monthOptionsHtml(from);
    form.to.innerHTML = monthOptionsHtml(to);
    form.formNo.value = state.settings.formNo;
    updateExportInfo();
    $('#exportDialog').showModal();
  }
  function exportSelection() {
    const form = $('#exportForm');
    let a = form.from.value, b = form.to.value; if (a > b) [a, b] = [b, a];
    const months = monthsBetween(a, b);
    const posts = form.applyFilters.checked ? filtered({ period: true }) : state.posts.slice();
    return { months, posts, a, b };
  }
  function updateExportInfo() {
    const { months, posts } = exportSelection();
    const n = posts.filter(p => months.includes(monthOf(p))).length;
    $('#exportInfo').textContent = `${plural(months.length, 'month')} · ${plural(n, 'post')}`;
  }
  ['change', 'input'].forEach(ev => $('#exportForm').addEventListener(ev, updateExportInfo));
  function filterSummary() {
    const f = state.ui.filters, parts = [];
    if (f.channels.length) parts.push(f.channels.join(', '));
    if (f.statuses.length) parts.push(f.statuses.map(statusLabel).join(', '));
    if (f.type) parts.push(f.type);
    if (f.topic) parts.push(f.topic);
    if (f.link === 'has') parts.push('with link'); if (f.link === 'missing') parts.push('missing link');
    if (f.q) parts.push(`“${f.q}”`);
    return parts.length ? `Filtered: ${parts.join(' · ')}` : '';
  }
  async function logoForExcel() {
    try {
      const blob = await (await fetch('assets/logo.png')).blob();
      return await new Promise(res => { const r = new FileReader(); r.onload = () => res({ base64: r.result, extension: 'png' }); r.onerror = () => res(null); r.readAsDataURL(blob); });
    } catch (e) { return null; }
  }
  $('#exportForm').addEventListener('submit', async e => {
    e.preventDefault();
    if (!window.ExcelJS) { toast('Excel library failed to load – check your internet connection.'); return; }
    const form = e.target;
    const { months, posts, a, b } = exportSelection();
    state.settings.formNo = form.formNo.value.trim() || state.settings.formNo; saveSettings();
    const btn = form.querySelector('[type=submit]'); btn.disabled = true; btn.textContent = 'Building…';
    try {
      const wb = X.buildCalendarWorkbook(window.ExcelJS, {
        posts, months, channels: state.channels, formNo: state.settings.formNo, logo: await logoForExcel(),
        includeList: form.includeList.checked, subtitle: form.applyFilters.checked ? filterSummary() : ''
      });
      const buf = await wb.xlsx.writeBuffer();
      const tag = k => `${M.MONTHS_SHORT[Number(k.slice(5)) - 1]}${k.slice(2, 4)}`;
      download(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        `Media_Plan_Calendar_${tag(a)}${a !== b ? '-' + tag(b) : ''}.xlsx`);
      $('#exportDialog').close();
      toast(`Exported ${plural(months.length, 'month')} to Excel`);
    } catch (err) { console.error(err); toast(`Export failed: ${err.message}`); }
    btn.disabled = false; btn.textContent = 'Download .xlsx';
  });

  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 500);
  }

  // ------------------------------------------------------------ import
  let pendingImport = null;
  async function importExcelFile(file) {
    if (!window.ExcelJS) { toast('Excel library failed to load – check your internet connection.'); return; }
    try {
      const wb = new window.ExcelJS.Workbook();
      await wb.xlsx.load(await file.arrayBuffer());
      const res = X.parseWorkbook(wb);
      if (!res.months.length) { toast('No month sheets found (expected sheets like “Nov_2026” with a MONDAY…SUNDAY header).'); return; }
      pendingImport = { kind: 'excel', res, name: file.name };
      const counts = {}; res.posts.forEach(p => { counts[p.month] = (counts[p.month] || 0) + 1; });
      $('#importBody').innerHTML = `<div class="import-summary">
        <p>Found <b>${plural(res.posts.length, 'post')}</b> in <b>${plural(res.months.length, 'month sheet')}</b> in <i>${esc(file.name)}</i>.</p>
        <ul>${res.months.map(m => `<li>${M.monthLabel(m)} – ${counts[m] || 0}</li>`).join('')}</ul>
        <label class="check" style="display:flex;gap:8px;align-items:flex-start"><input type="radio" name="mode" value="months" checked> <span><b>Update these months only</b><br><span class="muted">Other months stay as they are. Links, notes and topics you added on the website are kept for matching posts.</span></span></label>
        <label class="check" style="display:flex;gap:8px;align-items:flex-start"><input type="radio" name="mode" value="all"> <span><b>Replace everything</b><br><span class="muted">Website data becomes exactly what is in this workbook (matching links are still kept).</span></span></label>
      </div>`;
      $('#importDialog').showModal();
    } catch (err) { console.error(err); toast(`Could not read the workbook: ${err.message}`); }
  }
  function applyExcelImport(res, mode) {
    const keyOf = p => `${p.date}|${p.channel}|${p.title.toLowerCase().replace(/\s+/g, ' ')}`;
    const months = new Set(res.posts.map(p => p.month)); // empty template sheets don't wipe website data
    const replaced = state.posts.filter(p => mode === 'all' || months.has(p.month || monthOf(p)));
    const keep = state.posts.filter(p => !replaced.includes(p));
    const byKey = new Map();
    replaced.forEach(p => { const k = keyOf(p); if (!byKey.has(k)) byKey.set(k, []); byKey.get(k).push(p); });
    const used = new Set();
    const same = (a, b) => ['date', 'endDate', 'channel', 'title', 'status', 'type', 'link', 'notes'].every(f => (a[f] || '') === (b[f] || '')) &&
      (a.topics || []).join('|') === (b.topics || []).join('|');
    let changedCount = 0;
    const incoming = res.posts.map(np => {
      const old = (byKey.get(keyOf(np)) || []).find(o => !used.has(o.id));
      let out = np;
      if (old) {
        used.add(old.id);
        out = Object.assign({}, np, { id: old.id, link: old.link || np.link, notes: old.notes || np.notes, topics: old.topics && old.topics.length ? old.topics : np.topics, type: old.type || np.type });
        if (same(out, old)) return old;
      }
      out.updatedAt = new Date().toISOString(); state.changed.add(out.id); state.deleted.delete(out.id); changedCount++;
      return out;
    });
    replaced.forEach(p => { if (!used.has(p.id)) { state.deleted.add(p.id); state.changed.delete(p.id); changedCount++; } });
    state.posts = keep.concat(incoming);
    saveLocal(); state.loadError = ''; renderAll();
    toast(`Imported ${plural(incoming.length, 'post')} · ${plural(changedCount, 'change')}` + (hasGithub() && changedCount ? ' – click “Save to GitHub” to share.' : ''));
  }
  async function importJsonFile(file) {
    try {
      const data = JSON.parse(await file.text());
      const posts = Array.isArray(data) ? data : data.posts;
      if (!Array.isArray(posts)) throw new Error('No “posts” array in file');
      pendingImport = { kind: 'json', posts, channels: data.channels };
      $('#importBody').innerHTML = `<div class="import-summary"><p>Restore <b>${plural(posts.length, 'post')}</b> from <i>${esc(file.name)}</i>? This replaces all posts currently shown.</p></div>`;
      $('#importDialog').showModal();
    } catch (err) { toast(`Could not read backup: ${err.message}`); }
  }
  $('#importForm').addEventListener('submit', e => {
    e.preventDefault();
    if (!requireEdit()) { $('#importDialog').close(); return; }
    const pi = pendingImport; pendingImport = null;
    $('#importDialog').close();
    if (!pi) return;
    if (pi.kind === 'excel') applyExcelImport(pi.res, (e.target.mode && e.target.mode.value) || 'months');
    else {
      state.posts.forEach(p => state.deleted.add(p.id));
      state.posts = pi.posts.map(p => Object.assign({ topics: [], status: 'planned', link: '', notes: '', endDate: '' }, p, { id: p.id || M.newId() }));
      if (Array.isArray(pi.channels) && pi.channels.length) state.channels = pi.channels;
      state.posts.forEach(p => { state.changed.add(p.id); state.deleted.delete(p.id); });
      saveLocal(); state.loadError = ''; renderAll(); toast('Backup restored');
    }
  });

  // ------------------------------------------------------------ GitHub dialog
  function openGithub() {
    const f = $('#githubForm'); const s = state.settings;
    f.owner.value = s.owner; f.repo.value = s.repo; f.branch.value = s.branch || 'main'; f.path.value = s.path || 'data/posts.json'; f.token.value = s.token; f.userName.value = s.userName || '';
    $('#githubDialog').showModal();
  }
  function readGithubForm() {
    const f = $('#githubForm');
    return { owner: f.owner.value.trim(), repo: f.repo.value.trim(), branch: f.branch.value.trim() || 'main', path: f.path.value.trim() || 'data/posts.json', token: f.token.value.trim(), userName: f.userName.value.trim() };
  }
  $('#githubForm').addEventListener('submit', e => {
    e.preventDefault();
    const prevToken = state.settings.token;
    Object.assign(state.settings, readGithubForm());
    if (state.settings.token !== prevToken) state.settings.ghLogin = '';
    saveSettings();
    $('#githubDialog').close(); renderAll();
    if (state.settings.token && !state.settings.ghLogin) fetchGhUser(state.settings.token).then(n => { if (n) { state.settings.ghLogin = n; saveSettings(); } });
    toast(hasGithub() ? 'GitHub sync configured' : 'Settings saved (add a token to enable saving)');
  });
  $('#btnTestGithub').addEventListener('click', async () => {
    const s = readGithubForm();
    if (!s.owner || !s.repo || !s.token) { toast('Fill in owner, repository and token first'); return; }
    try {
      const r = await fetch(`https://api.github.com/repos/${encodeURIComponent(s.owner)}/${encodeURIComponent(s.repo)}`, { headers: { Authorization: `Bearer ${s.token}`, Accept: 'application/vnd.github+json' } });
      const j = await r.json();
      if (!r.ok) throw new Error(j.message || r.status);
      const who = await fetchGhUser(s.token);
      if (who) { state.settings.ghLogin = who; saveSettings(); if (!$('#githubForm').userName.value) $('#githubForm').userName.placeholder = who; }
      toast(j.permissions && j.permissions.push ? `✓ Connected to ${j.full_name} with write access${who ? ' as ' + who : ''}` : `Connected to ${j.full_name}, but the token cannot write (needs Contents: Read and write)`);
    } catch (err) { toast(`Connection failed: ${err.message}`); }
  });

  // ------------------------------------------------------------ toast / tooltip / clipboard
  let toastTimer;
  function toast(msg, actionLabel, action) {
    const t = $('#toast');
    t.innerHTML = `<span>${esc(msg)}</span>` + (actionLabel ? `<button type="button">${esc(actionLabel)}</button>` : '');
    if (actionLabel) t.querySelector('button').onclick = () => { t.classList.remove('show'); action(); };
    t.classList.add('show');
    clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), actionLabel ? 6000 : 3500);
  }
  function copyText(text, msg) {
    (navigator.clipboard ? navigator.clipboard.writeText(text) : Promise.reject()).then(() => toast(msg || 'Copied'), () => {
      const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); toast(msg || 'Copied'); } catch (e) { toast(text); } ta.remove();
    });
  }
  const tip = $('#tooltip');
  document.addEventListener('mouseover', e => {
    const el = e.target.closest('.post');
    if (!el || window.matchMedia('(hover: none)').matches) return;
    const p = getPost(el.dataset.id); if (!p) return;
    tip.innerHTML = `<b>${esc(p.title)}</b><div class="meta">${esc(p.channel)} · ${esc(p.type)} · ${statusLabel(p.status)}</div><div class="meta">${p.date ? fmtDate(p.date, true) + (p.endDate ? ' → ' + fmtDate(p.endDate, true) : '') : 'Unscheduled'}</div>${p.link ? `<div class="meta">🔗 ${esc(hostOf(p.link))}</div>` : ''}${p.notes ? `<div class="meta" style="margin-top:4px">${esc(p.notes)}</div>` : ''}`;
    tip.hidden = false;
  });
  document.addEventListener('mousemove', e => {
    if (tip.hidden) return;
    const x = Math.min(e.clientX + 14, window.innerWidth - tip.offsetWidth - 8);
    const y = e.clientY + 16 + tip.offsetHeight > window.innerHeight ? e.clientY - tip.offsetHeight - 10 : e.clientY + 16;
    tip.style.left = x + 'px'; tip.style.top = y + 'px';
  });
  document.addEventListener('mouseout', e => { if (e.target.closest('.post') && !(e.relatedTarget && e.relatedTarget.closest && e.relatedTarget.closest('.post') === e.target.closest('.post'))) tip.hidden = true; });

  // ------------------------------------------------------------ events
  $$('.tab').forEach(t => t.addEventListener('click', () => switchView(t.dataset.view)));
  $('#btnFilters').addEventListener('click', () => { const o = $('.filters').classList.toggle('open'); $('#btnFilters').setAttribute('aria-expanded', String(o)); });
  let qTimer;
  $('#fSearch').addEventListener('input', e => { clearTimeout(qTimer); qTimer = setTimeout(() => setFilters({ q: e.target.value.trim() }), 160); });
  $('#fFrom').addEventListener('change', e => { const v = e.target.value; const to = state.ui.filters.to; setFilters({ from: v, to: to && v && to < v ? v : to }); });
  $('#fTo').addEventListener('change', e => { const v = e.target.value; const fr = state.ui.filters.from; setFilters({ to: v, from: fr && v && fr > v ? v : fr }); });
  $$('.presets button').forEach(b => b.addEventListener('click', () => {
    const y = THIS_MONTH.slice(0, 4);
    const p = { month: [THIS_MONTH, THIS_MONTH], quarter: [addMonths(THIS_MONTH, -2), THIS_MONTH], year: [`${y}-01`, `${y}-12`], all: ['', ''] }[b.dataset.preset];
    setFilters({ from: p[0], to: p[1] });
  }));
  $('#fChannels').addEventListener('click', e => {
    const c = e.target.closest('[data-channel]'); if (!c) return;
    const s = new Set(state.ui.filters.channels); s.has(c.dataset.channel) ? s.delete(c.dataset.channel) : s.add(c.dataset.channel);
    setFilters({ channels: [...s] });
  });
  $('#fStatuses').addEventListener('click', e => {
    const c = e.target.closest('[data-status]'); if (!c) return;
    const s = new Set(state.ui.filters.statuses); s.has(c.dataset.status) ? s.delete(c.dataset.status) : s.add(c.dataset.status);
    setFilters({ statuses: [...s] });
  });
  $('#fType').addEventListener('change', e => setFilters({ type: e.target.value }));
  $('#fTopic').addEventListener('change', e => setFilters({ topic: e.target.value }));
  $('#fLink').addEventListener('change', e => setFilters({ link: e.target.value }));
  $('#btnClear').addEventListener('click', () => { state.ui.filters = defaultFilters(); saveUi(); renderAll(); });

  $('#btnBulk').addEventListener('click', () => openBulk());
  $('#btnSwitchBulk').addEventListener('click', () => {
    const f = $('#postForm'); const pre = f.title.value.trim() ? [{ title: f.title.value.trim(), date: f.date.value, channel: f.channel.value, status: editing && editing.status, link: f.link.value.trim() }] : null;
    closeEditor(); openBulk(pre ? pre.concat([{ date: pre[0].date, channel: pre[0].channel, status: pre[0].status }]) : null);
  });
  $('#btnNew').addEventListener('click', () => openEditor(null, { date: state.ui.view === 'calendar' && state.ui.calMonth !== THIS_MONTH ? `${state.ui.calMonth}-01` : TODAY }));
  $('#btnExport').addEventListener('click', openExport);
  $('#syncPill').addEventListener('click', () => (dirtyCount() && hasGithub() ? saveToGithub() : (apiMode() ? (state.session ? openAccountMenu() : openLogin()) : openGithub())));
  $('#calPrev').addEventListener('click', () => { state.ui.calMonth = addMonths(state.ui.calMonth, -1); state.expanded.clear(); renderCalendar(); });
  $('#calNext').addEventListener('click', () => { state.ui.calMonth = addMonths(state.ui.calMonth, 1); state.expanded.clear(); renderCalendar(); });
  $('#calToday').addEventListener('click', () => { state.ui.calMonth = THIS_MONTH; renderCalendar(); });
  $$('.seg [data-layout]').forEach(b => b.addEventListener('click', () => { state.ui.layout = b.dataset.layout; saveUi(); renderCalendar(); }));
  $$('#postsTable th[data-sort]').forEach(th => th.addEventListener('click', () => {
    const k = th.dataset.sort; const s = state.ui.sort;
    state.ui.sort = { key: k, dir: s.key === k && s.dir === 'asc' ? 'desc' : 'asc' }; saveUi(); renderList();
  }));

  // menu
  const menu = $('#menu');
  $('#btnMenu').addEventListener('click', e => { e.stopPropagation(); menu.hidden = !menu.hidden; $('#btnMenu').setAttribute('aria-expanded', String(!menu.hidden)); });
  document.addEventListener('click', e => { if (!menu.hidden && !e.target.closest('.menu-wrap')) menu.hidden = true; });
  function runAction(a) {
    menu.hidden = true;
    if (a === 'import-excel') $('#fileExcel').click();
    else if (a === 'import-json') $('#fileJson').click();
    else if (a === 'export-json') download(new Blob([JSON.stringify(buildDoc(state.posts), null, 1)], { type: 'application/json' }), `media-plan-backup-${TODAY}.json`);
    else if (a === 'github') openGithub();
    else if (a === 'login') openLogin();
    else if (a === 'logout') logout();
    else if (a === 'password') openPassword(false);
    else if (a === 'users') openUsers();
    else if (a === 'profile') openProfile();
    else if (a === 'activity') openActivity();
    else if (a === 'reload') loadData();
    else if (a === 'discard') {
      if (!dirtyCount()) { toast('No unsaved changes'); return; }
      const backup = lsGet(LS_STATE, null);
      lsSet(LS_STATE, { posts: [], changed: [], deleted: [], baseUpdatedAt: '' });
      loadData({ ignoreLocal: true }).then(() => toast('Unsaved changes discarded', 'Undo', () => { lsSet(LS_STATE, backup); loadData(); }));
    } else if (a === 'theme') {
      const cur = document.documentElement.dataset.theme || (window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
      state.settings.theme = cur === 'dark' ? 'light' : 'dark'; saveSettings();
      document.documentElement.dataset.theme = state.settings.theme; renderAll();
    }
  }
  document.addEventListener('click', e => { const b = e.target.closest('[data-action]'); if (b) runAction(b.dataset.action); });
  $('#fileExcel').addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; if (f) importExcelFile(f); });
  $('#fileJson').addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; if (f) importJsonFile(f); });
  $$('dialog [data-close]').forEach(b => b.addEventListener('click', () => b.closest('dialog').close()));

  // delegated clicks in content
  document.querySelector('main').addEventListener('click', e => {
    if (e.target.closest('[data-stop]')) return; // link icon inside chip
    const t = e.target;
    const kpi = t.closest('[data-kpi]');
    if (kpi) {
      const k = kpi.dataset.kpi;
      if (k === 'nolink') setFilters({ statuses: ['published'], link: 'missing' });
      else setFilters({ statuses: state.ui.filters.statuses.length === 1 && state.ui.filters.statuses[0] === k ? [] : [k] });
      switchView('list'); return;
    }
    const nb = t.closest('[data-new]');
    if (nb) { openEditor(null, { date: nb.dataset.new, channel: nb.dataset.newChannel || state.channels[0] }); return; }
    const ex = t.closest('[data-expand]');
    if (ex) { const d = ex.dataset.expand; state.expanded.has(d) ? state.expanded.delete(d) : state.expanded.add(d); renderCalendar(); return; }
    const op = t.closest('[data-open]');
    if (op) { const p = getPost(op.dataset.open); if (p) openEditor(p); return; }
    const chip = t.closest('.post');
    if (chip) { const p = getPost(chip.dataset.id); if (p) { tip.hidden = true; openEditor(p); } return; }
    const cp = t.closest('[data-copy]');
    if (cp) { copyText(cp.dataset.copy, 'Link copied'); return; }
    const al = t.closest('[data-addlink]');
    if (al) {
      const id = al.dataset.addlink;
      al.parentElement.innerHTML = `<form class="inline-link" data-linkform="${esc(id)}"><input type="url" placeholder="https://…" required aria-label="Post link"><button class="btn btn-sm btn-primary">Save</button></form>`;
      $(`[data-linkform="${CSS.escape(id)}"] input`).focus();
      return;
    }
    const cell = t.closest('.day, .pcell');
    if (cell && !t.closest('button') && cell.dataset.date) {
      openEditor(null, { date: cell.dataset.date, channel: cell.dataset.channel || state.channels[0] });
    }
  });
  document.querySelector('main').addEventListener('submit', e => {
    const f = e.target.closest('[data-linkform]'); if (!f) return;
    e.preventDefault();
    if (!requireEdit()) return;
    const url = f.querySelector('input').value.trim();
    if (!isUrl(url)) { toast('Enter a full URL starting with https://'); return; }
    const p = getPost(f.dataset.linkform); if (!p) return;
    const before = Object.assign({}, p);
    const copy = Object.assign({}, p, { link: url });
    const marked = copy.status !== 'published';
    if (marked) copy.status = 'published';
    upsert(copy);
    toast(marked ? 'Link saved · marked as Published' : 'Link saved', 'Undo', () => upsert(before));
  });
  document.querySelector('main').addEventListener('change', e => {
    const s = e.target.closest('[data-status-for]'); if (!s) return;
    if (!requireEdit()) { renderList(); return; }
    const p = getPost(s.dataset.statusFor); if (!p) return;
    upsert(Object.assign({}, p, { status: s.value }));
  });
  document.querySelector('main').addEventListener('keydown', e => {
    if ((e.key === 'Enter' || e.key === ' ') && e.target.classList.contains('post')) { e.preventDefault(); const p = getPost(e.target.dataset.id); if (p) openEditor(p); }
  });

  // drag & drop
  let dragId = null;
  document.addEventListener('dragstart', e => {
    const el = e.target.closest && e.target.closest('.post'); if (!el) return;
    dragId = el.dataset.id; el.classList.add('dragging'); tip.hidden = true;
    e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', dragId);
  });
  document.addEventListener('dragend', e => { const el = e.target.closest && e.target.closest('.post'); if (el) el.classList.remove('dragging'); $$('.drop').forEach(d => d.classList.remove('drop')); dragId = null; });
  document.addEventListener('dragover', e => {
    const c = e.target.closest && e.target.closest('.day[data-date], .pcell[data-date]');
    if (!c || !dragId) return;
    e.preventDefault(); e.dataTransfer.dropEffect = 'move';
    $$('.drop').forEach(d => { if (d !== c) d.classList.remove('drop'); }); c.classList.add('drop');
  });
  document.addEventListener('drop', e => {
    const c = e.target.closest && e.target.closest('.day[data-date], .pcell[data-date]');
    if (!c || !dragId) return;
    e.preventDefault();
    movePost(dragId, c.dataset.date, c.dataset.channel || null);
  });

  // keyboard shortcuts
  document.addEventListener('keydown', e => {
    if (e.target.matches('input, textarea, select') || document.querySelector('dialog[open]')) return;
    if (e.key === '/') { e.preventDefault(); $('#fSearch').focus(); }
    else if (e.key === 'n' && !e.metaKey && !e.ctrlKey) { e.preventDefault(); $('#btnNew').click(); }
    else if (state.ui.view === 'calendar' && e.key === 'ArrowLeft') $('#calPrev').click();
    else if (state.ui.view === 'calendar' && e.key === 'ArrowRight') $('#calNext').click();
  });

  function handleHash() {
    const m = location.hash.match(/^#post=(.+)$/);
    if (m) { const p = getPost(decodeURIComponent(m[1])); if (p && !$('#postDialog').open) openEditor(p); }
  }
  window.addEventListener('hashchange', handleHash);
  window.addEventListener('beforeunload', e => { if (dirtyCount()) { e.preventDefault(); e.returnValue = ''; } });

  // change history events
  $('#btnActivity').addEventListener('click', openActivity);
  $('#notice').addEventListener('click', e => {
    if (e.target.closest('[data-act-open]')) openActivity();
    else if (e.target.closest('[data-act-dismiss]')) markSeen();
  });
  $('#activityBody').addEventListener('click', e => {
    const r = e.target.closest('[data-restore]'); if (r) { restoreFromActivity(r.dataset.restore); return; }
    const o = e.target.closest('[data-act-post]'); if (o) { const p = getPost(o.dataset.actPost); if (p) { $('#activityDialog').close(); openEditor(p); } }
  });
  $('#btnDesktop').addEventListener('click', async () => {
    if (!('Notification' in window)) return;
    if (state.settings.desktopNotify && Notification.permission === 'granted') { state.settings.desktopNotify = false; saveSettings(); renderActivity(); toast('Desktop alerts turned off'); return; }
    let perm = Notification.permission;
    try { if (perm === 'default') perm = await Notification.requestPermission(); } catch (err) { perm = 'denied'; }
    state.settings.desktopNotify = perm === 'granted'; saveSettings(); renderActivity();
    toast(perm === 'granted' ? 'Desktop alerts on – you will be notified about changes while this tab is open in the background' : 'Notifications are blocked in this browser. Allow them in the site settings (padlock icon).');
  });
  setInterval(pollRemote, POLL_MS);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) pollRemote(); });


  // ------------------------------------------------------------ sign-in (login service)
  async function api(path, opts = {}) {
    const headers = { 'Content-Type': 'application/json' };
    if (state.session && state.session.token && !opts.noAuth) headers.Authorization = `Bearer ${state.session.token}`;
    let res;
    try {
      res = await fetch(API + path, { method: opts.method || 'GET', headers, body: opts.body ? JSON.stringify(opts.body) : undefined });
    } catch (e) { throw new Error('Could not reach the login service. Check your internet connection.'); }
    const j = await res.json().catch(() => ({}));
    if (res.status === 401 && !opts.noAuth && state.session) { setSession(null); toast(j.error || 'Please sign in again.'); }
    if (!res.ok) throw new Error(j.error || `Error ${res.status}`);
    return j;
  }
  function setSession(sess) {
    state.session = sess;
    if (sess) lsSet(LS_SESSION, sess); else { try { localStorage.removeItem(LS_SESSION); } catch (e) { /* ignore */ } }
    renderAccount(); renderAll();
  }
  const canEdit = () => !apiMode() || hasGithub();
  function requireEdit() {
    if (canEdit()) return true;
    if (state.session && state.session.user && state.session.user.mustChange) openPassword(true);
    else openLogin('Sign in to add or change posts.');
    return false;
  }
  function initials(name) { return String(name || '?').split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0].toUpperCase()).join('') || '?'; }
  function renderAccount() {
    const wrap = $('#accountWrap');
    if (!apiMode()) { wrap.hidden = true; return; }
    wrap.hidden = false;
    $$('[data-action="github"]').forEach(b => { b.hidden = true; });
    const u = state.session && state.session.user;
    const btn = $('#btnAccount');
    if (!u) {
      btn.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/></svg> Sign in';
      btn.classList.remove('signed');
    } else {
      btn.innerHTML = `<span class="avatar">${esc(initials(u.name))}</span><span class="acct-name">${esc(u.name)}</span>${u.role === 'admin' ? '<span class="role-tag">Admin</span>' : ''}`;
      btn.classList.add('signed');
      $('#acctInfo').innerHTML = `<b>${esc(u.name)}</b><span class="muted">${esc(u.email)}</span><span class="muted">${u.role === 'admin' ? 'Admin' : 'Editor'}</span>`;
      $('#acctUsers').hidden = u.role !== 'admin';
    }
    $('#btnNew').title = u ? 'Add a post' : 'Sign in to add posts';
  }
  function openAccountMenu() { const m = $('#accountMenu'); m.hidden = false; $('#btnAccount').setAttribute('aria-expanded', 'true'); }
  $('#btnAccount').addEventListener('click', e => {
    e.stopPropagation();
    if (!state.session) { openLogin(); return; }
    const m = $('#accountMenu'); m.hidden = !m.hidden; $('#btnAccount').setAttribute('aria-expanded', String(!m.hidden));
  });
  document.addEventListener('click', e => { const m = $('#accountMenu'); if (m && !m.hidden && !e.target.closest('#accountWrap')) m.hidden = true; });
  $('#accountMenu').addEventListener('click', e => { if (e.target.closest('[data-action]')) $('#accountMenu').hidden = true; });

  function openLogin(reason) {
    if (!apiMode()) { openGithub(); return; }
    const f = $('#loginForm');
    $('#loginReason').textContent = reason || 'Sign in with the email your admin added.';
    $('#loginError').textContent = '';
    f.password.value = '';
    if (!f.email.value) f.email.value = lsGet('mpc.v1.lastEmail', '') || '';
    $('#loginDialog').showModal();
    setTimeout(() => (f.email.value ? f.password : f.email).focus(), 30);
  }
  $('#loginForm').addEventListener('submit', async e => {
    e.preventDefault();
    const f = e.target, btn = f.querySelector('[type=submit]');
    $('#loginError').textContent = '';
    btn.disabled = true; btn.textContent = 'Signing in…';
    try {
      const r = await api('/api/login', { method: 'POST', body: { email: f.email.value.trim(), password: f.password.value }, noAuth: true });
      lsSet('mpc.v1.lastEmail', f.email.value.trim());
      setSession({ token: r.token, user: r.user });
      $('#loginDialog').close();
      if (r.user.mustChange) openPassword(true);
      else { toast(`Welcome, ${r.user.name}`); if (dirtyCount()) scheduleSync(); }
    } catch (err) { $('#loginError').textContent = err.message; }
    btn.disabled = false; btn.textContent = 'Sign in';
  });
  function logout() {
    if (dirtyCount() && !confirmLeave()) return;
    setSession(null);
    toast('Signed out');
  }
  function confirmLeave() {
    // unsaved local changes stay in this browser; just inform
    toast(`You have ${plural(dirtyCount(), 'unsaved change')} – they stay in this browser until someone signs in here again.`);
    return true;
  }

  function openPassword(required) {
    const f = $('#passwordForm');
    f.reset();
    const u = state.session && state.session.user;
    $('#pwTitle').textContent = required ? 'Set your password' : 'Change password';
    $('#pwIntro').textContent = required ? 'Welcome! Choose your own password (at least 8 characters). You can also check how your name is shown in the change history.' : 'Choose a new password (at least 8 characters).';
    $('#pwCurrentWrap').hidden = !!required;
    $('#pwNameWrap').hidden = !required;
    f.name.value = u ? u.name : '';
    $('#pwError').textContent = '';
    $('#passwordDialog').dataset.required = required ? '1' : '';
    $('#passwordDialog').showModal();
  }
  $('#passwordDialog').addEventListener('cancel', e => { if ($('#passwordDialog').dataset.required) { e.preventDefault(); } });
  $('#passwordForm').addEventListener('submit', async e => {
    e.preventDefault();
    const f = e.target;
    if (f.next.value.length < 8) { $('#pwError').textContent = 'Use at least 8 characters.'; return; }
    if (f.next.value !== f.confirm.value) { $('#pwError').textContent = 'The two passwords do not match.'; return; }
    try {
      const r = await api('/api/password', { method: 'POST', body: { current: f.current.value, next: f.next.value, name: f.name.value.trim() } });
      setSession({ token: r.token, user: r.user });
      $('#passwordDialog').dataset.required = '';
      $('#passwordDialog').close();
      toast('Password saved – you can now add and edit posts');
      if (dirtyCount()) scheduleSync();
    } catch (err) { $('#pwError').textContent = err.message; }
  });
  $('#pwCancel').addEventListener('click', () => {
    if ($('#passwordDialog').dataset.required) { setSession(null); }
    $('#passwordDialog').close();
  });

  function openProfile() {
    const u = state.session && state.session.user; if (!u) return;
    $('#profileForm').name.value = u.name;
    $('#profileDialog').showModal();
  }
  $('#profileForm').addEventListener('submit', async e => {
    e.preventDefault();
    try {
      const r = await api('/api/profile', { method: 'POST', body: { name: e.target.name.value.trim() } });
      setSession(Object.assign({}, state.session, { user: r.user }));
      $('#profileDialog').close(); toast('Name updated');
    } catch (err) { toast(err.message); }
  });

  // ---------- admin: manage users
  let usersList = [];
  async function openUsers() {
    $('#usersDialog').showModal();
    $('#newUserResult').hidden = true;
    await loadUsersList();
  }
  async function loadUsersList() {
    $('#usersBody').innerHTML = '<tr><td colspan="5" class="empty">Loading…</td></tr>';
    try { usersList = (await api('/api/users')).users; renderUsers(); }
    catch (err) { $('#usersBody').innerHTML = `<tr><td colspan="5" class="empty">${esc(err.message)}</td></tr>`; }
  }
  function renderUsers() {
    const me = state.session && state.session.user ? state.session.user.email : '';
    const act = usersList.filter(u => u.active).length;
    $('#usersCount').textContent = `${usersList.length} ${usersList.length === 1 ? 'person' : 'people'} · ${act} active`;
    $('#usersBody').innerHTML = usersList.map(u => {
      const self = u.email === me;
      return `<tr data-email="${esc(u.email)}" class="${u.active ? '' : 'inactive'}">
        <td><b>${esc(u.name)}</b>${self ? ' <span class="muted">(you)</span>' : ''}<div class="muted small">${esc(u.email)}</div>${u.mustChange ? '<div class="muted small">Has not set a password yet</div>' : ''}</td>
        <td><select data-u-role ${self ? 'disabled' : ''} aria-label="Role"><option value="editor"${u.role === 'editor' ? ' selected' : ''}>Editor</option><option value="admin"${u.role === 'admin' ? ' selected' : ''}>Admin</option></select></td>
        <td><button type="button" class="toggle ${u.active ? 'on' : ''}" data-u-active ${self ? 'disabled' : ''} aria-pressed="${u.active}" title="${u.active ? 'Click to deactivate' : 'Click to activate'}"><span></span>${u.active ? 'Active' : 'Inactive'}</button></td>
        <td><button type="button" class="btn btn-sm" data-u-reset>Reset password</button></td>
        <td>${self ? '' : '<button type="button" class="btn btn-sm btn-danger-ghost" data-u-del>Remove</button>'}</td>
      </tr>`;
    }).join('') || '<tr><td colspan="5" class="empty">No people yet. Add the first email above.</td></tr>';
  }
  function showTempPassword(email, pw, intro) {
    const box = $('#newUserResult');
    box.innerHTML = `<div><b>${esc(intro)}</b></div>
      <div>Email: <code>${esc(email)}</code> · Temporary password: <code class="pw">${esc(pw)}</code>
      <button type="button" class="btn btn-sm" data-copy-pw>Copy login details</button></div>
      <div class="muted small">Share this with the person (e.g. on Teams). They'll choose their own password at first sign-in. It isn't shown again.</div>`;
    box.querySelector('[data-copy-pw]').onclick = () => copyText(`Media Plan Calendar\n${location.origin}${location.pathname}\nEmail: ${email}\nTemporary password: ${pw}`, 'Login details copied');
    box.hidden = false;
  }
  $('#newUserForm').addEventListener('submit', async e => {
    e.preventDefault();
    const f = e.target, btn = f.querySelector('[type=submit]');
    btn.disabled = true;
    try {
      const r = await api('/api/users', { method: 'POST', body: { email: f.email.value.trim(), name: f.name.value.trim(), role: f.role.value } });
      showTempPassword(r.user.email, r.tempPassword, `${r.user.name} added`);
      f.reset(); await loadUsersList();
    } catch (err) { toast(err.message); }
    btn.disabled = false;
  });
  $('#usersBody').addEventListener('click', async e => {
    const tr = e.target.closest('tr[data-email]'); if (!tr) return;
    const email = tr.dataset.email; const u = usersList.find(x => x.email === email);
    try {
      if (e.target.closest('[data-u-active]')) {
        const r = await api('/api/users', { method: 'PATCH', body: { email, active: !u.active } });
        toast(`${r.user.name} is now ${r.user.active ? 'active' : 'inactive'}`); await loadUsersList();
      } else if (e.target.closest('[data-u-reset]')) {
        const r = await api('/api/users', { method: 'PATCH', body: { email, resetPassword: true } });
        showTempPassword(email, r.tempPassword, `New temporary password for ${r.user.name}`); await loadUsersList();
      } else if (e.target.closest('[data-u-del]')) {
        const b = e.target.closest('[data-u-del]');
        if (b.dataset.confirm !== '1') { b.dataset.confirm = '1'; b.textContent = 'Click again to remove'; setTimeout(() => { b.dataset.confirm = ''; b.textContent = 'Remove'; }, 4000); return; }
        await api('/api/users', { method: 'DELETE', body: { email } });
        toast(`${u.name} removed`); await loadUsersList();
      }
    } catch (err) { toast(err.message); }
  });
  $('#usersBody').addEventListener('change', async e => {
    const sel = e.target.closest('[data-u-role]'); if (!sel) return;
    const email = sel.closest('tr').dataset.email;
    try { const r = await api('/api/users', { method: 'PATCH', body: { email, role: sel.value } }); toast(`${r.user.name} is now ${r.user.role === 'admin' ? 'an admin' : 'an editor'}`); await loadUsersList(); }
    catch (err) { toast(err.message); loadUsersList(); }
  });

  async function initSession() {
    renderAccount();
    if (!apiMode() || !state.session) return;
    try {
      const r = await api('/api/me');
      setSession(Object.assign({}, state.session, { user: r.user }));
      if (r.user.mustChange) openPassword(true);
    } catch (e) { /* offline or signed out – handled in api() */ }
  }

  if (!window.Chart) console.warn('Chart.js not loaded – charts disabled');
  initSession();
  loadData();
})();
