/* DMS+ API client. Real mode talks to the Apps Script web app; demo mode (no API_URL) runs the same API in the browser. */
(function () {
  const CFG = window.DMS_CONFIG || {}; const URL_ = (CFG.API_URL || '').trim();
  const DEMO = !/^https:\/\/script\.google(usercontent)?\.com\//.test(URL_);
  const err = (code, msg) => { const e = new Error(msg || code); e.code = code; return e; };

  async function real(action, payload) {
    let res;
    try { res = await fetch(URL_, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ action }, payload)), redirect: 'follow' }); }
    catch (e) { throw err('offline', 'Tidak ada koneksi'); }
    let j; try { j = await res.json(); } catch (e) { throw err('server', 'Respons server tidak valid'); }
    if (!j.ok) throw err(j.error || 'server', j.error);
    return j;
  }

  /* ---------------- demo backend (same behaviour as apps-script/Code.gs) ---------------- */
  const L = { get(k, d) { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch (e) { return d; } }, set(k, v) { localStorage.setItem(k, JSON.stringify(v)); } };
  const seed = () => { if (L.get('demo_users')) return; const now = Date.now(); const mk = (username, password, role, rig, name, mustChange) => ({ username, password, role, rig, name, email: '', active: true, mustChange: !!mustChange, resetReq: '', tv: 1, createdAt: now, lastLogin: '' }); L.set('demo_users', [mk('admin', 'admin123', 'admin', '', 'Administrator', false), mk('rig-402', 'rig123', 'rig', 'PDSI #40.2', 'Rig 40.2', false), mk('rig-404', 'rig123', 'rig', 'PDSI #40.4/LDW2000-E', 'Rig 40.4', false), mk('spv', 'spv123', 'spv', '', 'Supervisor', false)]); L.set('demo_entries', {}); };
  const users = () => L.get('demo_users', []); const find = n => users().find(u => u.username.toLowerCase() === String(n || '').trim().toLowerCase());
  const save = u => { const l = users(); const i = l.findIndex(x => x.username === u.username); if (i >= 0) l[i] = u; else l.push(u); L.set('demo_users', l); };
  const pub = u => ({ username: u.username, name: u.name, role: u.role, rig: u.rig, email: u.email, mustChange: u.mustChange });
  const tok = u => btoa(u.username + '|' + u.tv);
  const auth = t => { if (!t) throw err('auth'); let p; try { p = atob(t).split('|'); } catch (e) { throw err('auth'); } const u = find(p[0]); if (!u || !u.active || u.tv !== +p[1]) throw err('auth'); return u; };
  const need = (u, r) => { if (!r.includes(u.role)) throw err('forbidden'); };
  const target = (u, q) => { if (u.role === 'admin' && q.acct && q.acct !== u.username) { const t = find(q.acct); if (!t || !['rig', 'admin'].includes(t.role)) throw err('not_found'); return t.username; } return u.username; };
  const strip = l => l.map(x => { const o = Object.assign({}, x); delete o.password; return o; });
  const rnd = () => { const c = 'abcdefghjkmnpqrstuvwxyz23456789'; let p = ''; for (let i = 0; i < 8; i++) p += c[Math.floor(Math.random() * c.length)]; return p; };
  const delay = () => new Promise(r => setTimeout(r, 120));
  async function demo(action, q) {
    seed(); await delay(); if (!navigator.onLine) throw err('offline');
    if (action === 'ping') return { ok: true, time: Date.now() };
    if (action === 'login') { const u = find(q.username); if (!u || !u.active || u.password !== String(q.password || '')) throw err('bad_credentials'); u.lastLogin = Date.now(); save(u); return { ok: true, token: tok(u), user: pub(u), time: Date.now() }; }
    if (action === 'forgot') { const u = find(q.username); if (u && u.active) { u.resetReq = Date.now(); save(u); } return { ok: true, emailed: false }; }
    const u = auth(q.token);
    if (action === 'me') return { ok: true, user: pub(u), time: Date.now() };
    if (action === 'changePassword') { if (q.oldPassword !== u.password) throw err('wrong_password'); if (String(q.newPassword || '').length < 6) throw err('weak_password'); if (q.newPassword === u.password) throw err('same_password'); u.password = q.newPassword; u.mustChange = false; u.tv++; u.resetReq = ''; save(u); return { ok: true, token: tok(u), user: pub(u) }; }
    if (action === 'pull') {
      const since = +q.since || 0, limit = Math.min(+q.limit || 300, 500); const E = L.get('demo_entries', {}); let res = [];
      const tg = u.role === 'rig' ? [u] : users().filter(x => (x.role === 'rig' || x.role === 'admin') && (!q.rig || q.rig === 'all' || q.rig === x.username));
      tg.forEach(tu => Object.values(E[tu.username] || {}).forEach(r => { if (r.srv <= since) return; const o = r.del ? { id: r.id, deleted: true } : JSON.parse(r.json); o.srvUpdated = r.srv; o.acct = tu.username; o.rigName = tu.rig || tu.username; res.push(o); }));
      res.sort((a, b) => a.srvUpdated - b.srvUpdated); const more = res.length > limit; if (more) res = res.slice(0, limit); return { ok: true, entries: res, more, time: Date.now() };
    }
    if (action === 'save') { need(u, ['rig', 'admin']); const tn = target(u, q); const E = L.get('demo_entries', {}); E[tn] = E[tn] || {}; const saved = []; let stamp = Date.now(); (q.entries || []).slice(0, 40).forEach(e => { const now = ++stamp; E[tn][e.id] = { id: e.id, srv: now, del: false, json: JSON.stringify(e) }; saved.push({ id: e.id, srvUpdated: now }); }); L.set('demo_entries', E); return { ok: true, saved, time: Date.now() }; }
    if (action === 'del') { need(u, ['rig', 'admin']); const tn = target(u, q); const E = L.get('demo_entries', {}); E[tn] = E[tn] || {}; E[tn][q.id] = { id: q.id, srv: Date.now(), del: true, json: '' }; L.set('demo_entries', E); return { ok: true, time: Date.now() }; }
    if (action === 'rigs') { need(u, ['admin', 'spv']); return { ok: true, rigs: users().filter(x => x.role === 'rig').map(x => ({ username: x.username, rig: x.rig || x.username })) }; }
    if (action === 'users') { need(u, ['admin']); return { ok: true, users: strip(users()) }; }
    if (action === 'userSave') {
      need(u, ['admin']); const d = q.user || {}; const un = String(d.username || '').trim().toLowerCase(); if (!/^[a-z0-9._-]{3,30}$/.test(un)) throw err('bad_username'); if (!['admin', 'rig', 'spv'].includes(d.role)) throw err('bad_role');
      const ex = find(q.originalUsername || un); let o; if (ex) { if (un !== ex.username.toLowerCase() && find(un)) throw err('username_taken'); o = ex; } else { if (find(un)) throw err('username_taken'); if (!d.password || d.password.length < 6) throw err('weak_password'); o = { createdAt: Date.now(), tv: 1, mustChange: true, resetReq: '', lastLogin: '', password: '' }; }
      const oldName = ex && ex.username; o.username = un; o.role = d.role; o.rig = d.role === 'rig' ? String(d.rig || '').trim() : ''; o.name = String(d.name || '').trim(); o.email = String(d.email || '').trim(); o.active = d.active !== false;
      if (u.username.toLowerCase() === un && (!o.active || o.role !== 'admin')) throw err('cannot_demote_self');
      if (ex && ex.role === 'admin' && (o.role !== 'admin' || !o.active) && !users().some(x => x.role === 'admin' && x.active && x.username !== ex.username)) throw err('need_one_admin');
      if (!ex) o.password = d.password;   /* existing accounts: password only changes through userReset */
      if (oldName && oldName !== un) { const l = users().filter(x => x.username !== oldName); L.set('demo_users', l); const E = L.get('demo_entries', {}); if (E[oldName]) { E[un] = E[oldName]; delete E[oldName]; L.set('demo_entries', E); } }
      save(o); return { ok: true, users: strip(users()) };
    }
    if (action === 'userDelete') { need(u, ['admin']); const t = find(q.username); if (!t) throw err('not_found'); if (t.username === u.username) throw err('cannot_delete_self'); L.set('demo_users', users().filter(x => x.username !== t.username)); return { ok: true, users: strip(users()) }; }
    if (action === 'userReset') { need(u, ['admin']); const t = find(q.username); if (!t) throw err('not_found'); const tp = rnd(); t.password = tp; t.mustChange = true; t.tv = (t.tv || 1) + 1; t.resetReq = ''; save(t); return { ok: true, tempPassword: tp, users: strip(users()) }; }
    if (action === 'userClearReset') { need(u, ['admin']); const t = find(q.username); if (!t) throw err('not_found'); t.resetReq = ''; save(t); return { ok: true, users: strip(users()) }; }
    throw err('unknown_action');
  }

  window.API = { demo: DEMO, call: (action, payload) => (DEMO ? demo : real)(action, payload || {}) };
})();
