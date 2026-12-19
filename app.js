/* Bản web độc lập: giao diện, tài khoản (Firebase), giám sát hoạt động */
{
  const $ = id => document.getElementById(id);
  const CFG = window.APP_CONFIG || {};
  const OWNER = String(CFG.ownerUser || 'khanh197vn').toLowerCase();
  const DOMAIN = CFG.emailDomain || 'pdfword.app';
  const OWNER_EMAIL = OWNER + '@' + DOMAIN;
  const S = { role: null, gid: null, grant: null, buf: null, file: null, pages: 0, blob: null, busy: false, grants: {}, accounts: {}, status: {}, openLog: null, openEdit: null, showCode: {}, unsub: [] };
  const ls = {
    get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* không có bộ nhớ */ } }
  };
  const pad = n => String(n).padStart(2, '0');
  const today = () => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); };
  const fmtDate = ms => { const d = new Date(ms); return pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear(); };
  const fmtTime = ms => { const d = new Date(ms); return pad(d.getHours()) + ':' + pad(d.getMinutes()) + ' ' + pad(d.getDate()) + '/' + pad(d.getMonth() + 1); };
  const daysLeft = exp => Math.ceil((exp - Date.now()) / 86400000);
  const addMonths = (ms, m) => { const d = new Date(ms); const day = d.getDate(); d.setMonth(d.getMonth() + m); if (d.getDate() < day) d.setDate(0); return d.getTime(); };
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const show = (id, on) => $(id).classList.toggle('hide', !on);
  const normUser = u => String(u || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/[^a-z0-9._-]/g, '');
  async function pbkdf2(text, salt) {
    const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(text), 'PBKDF2', false, ['deriveBits']);
    const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: new TextEncoder().encode(salt), iterations: 120000, hash: 'SHA-256' }, key, 256);
    return Array.from(new Uint8Array(bits)).slice(0, 16).map(x => x.toString(16).padStart(2, '0')).join('');
  }
  const credId = (u, p) => pbkdf2(normUser(u) + ':' + p, 'pdfword-dang-nhap-v2');
  function newPass() {
    const A = 'abcdefghjkmnpqrstuvwxyz23456789', r = new Uint32Array(8);
    crypto.getRandomValues(r);
    return Array.from(r, x => A[x % A.length]).join('');
  }
  function deviceId() {
    let d = ls.get('pw_dev', null);
    if (!d) { d = 'd' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10); ls.set('pw_dev', d); }
    return d;
  }
  function deviceName() {
    const u = navigator.userAgent;
    const os = /Android/i.test(u) ? 'Android' : /iPhone|iPad/i.test(u) ? 'iPhone/iPad' : /Windows/i.test(u) ? 'Windows' : /Mac OS/i.test(u) ? 'Mac' : /Linux/i.test(u) ? 'Linux' : 'Máy khác';
    const br = /Edg\//.test(u) ? 'Edge' : /Chrome\//.test(u) ? 'Chrome' : /Safari\//.test(u) ? 'Safari' : /Firefox\//.test(u) ? 'Firefox' : '';
    return (os + (br ? ' · ' + br : '')).slice(0, 40);
  }
  const ACT = { open: 'Đăng nhập / mở ứng dụng', start: 'Bắt đầu chuyển', done: 'Chuyển xong', error: 'Lỗi khi chuyển', download: 'Tải file Word', denied: 'Bị chặn', file: 'Chọn file', logout: 'Đăng xuất' };

  /* ================= Firebase ================= */
  let auth = null, db = null;
  function initFirebase() {
    if (!window.firebase || !CFG.firebase || !CFG.firebase.apiKey || /DIEN_|DAN_/.test(CFG.firebase.apiKey)) return false;
    firebase.initializeApp(CFG.firebase);
    auth = firebase.auth(); db = firebase.firestore();
    return true;
  }
  const doc = p => db.doc(p);
  const col = p => db.collection(p);

  /* ================= màn hình đăng nhập ================= */
  function denyAll(title, text) {
    show('gate', false); show('lock', true); show('appMain', false); show('who', false);
    $('lockTitle').textContent = title; $('lockText').textContent = text; show('loginForm', false);
  }
  let setupMode = false;
  function showLogin(msg, err) {
    show('gate', false); show('lock', true); show('appMain', false); show('who', false); show('loginForm', true);
    $('lockTitle').textContent = setupMode ? 'Tạo mật khẩu tài khoản chính' : 'Đăng nhập';
    $('lockText').textContent = setupMode ? 'Chỉ làm một lần: đặt mật khẩu (ít nhất 6 ký tự) cho tài khoản chính ' + OWNER + '.' : 'Nhập tên đăng nhập và mật khẩu được cấp.';
    show('lgPass2Box', setupMode); $('lgPass2').required = setupMode;
    $('lgBtn').textContent = setupMode ? 'Tạo tài khoản chính' : 'Đăng nhập';
    $('setupLink').textContent = setupMode ? 'Quay lại đăng nhập' : 'Lần đầu dùng tài khoản chính? Tạo mật khẩu';
    show('setupLink', setupMode || normUser($('lgUser').value) === OWNER);
    if (setupMode) $('lgUser').value = OWNER;
    $('lgPass').value = ''; $('lgPass2').value = '';
    $('lockMsg').textContent = msg || ''; $('lockMsg').className = 'msg' + (err ? ' err' : '');
  }
  $('lgUser').addEventListener('input', () => show('setupLink', setupMode || normUser($('lgUser').value) === OWNER));
  $('setupLink').addEventListener('click', () => { setupMode = !setupMode; showLogin(); });

  async function boot() {
    if (!initFirebase()) return denyAll('Chưa cấu hình', 'Ứng dụng chưa được kết nối Firebase. Hãy dán API key vào dòng apiKey trong tệp firebase-config.js trên GitHub.');
    let first = true;
    auth.onAuthStateChanged(async u => {
      if (u && u.email === OWNER_EMAIL) { S.role = 'owner'; return enterOwner(); }
      if (!first) return;
      first = false;
      const gid = ls.get('pw_gid', null);
      if (gid && await useGrant(gid, true)) return;
      showLogin();
    });
  }

  function grantProblem(g) {
    if (!g) return 'Tên đăng nhập hoặc mật khẩu không đúng.';
    if (g.locked) return 'Tài khoản này đang bị khoá. Hãy liên hệ tài khoản chính.';
    if (Date.now() > g.exp) return 'Tài khoản đã hết hạn từ ngày ' + fmtDate(g.exp) + '. Hãy liên hệ tài khoản chính để gia hạn.';
    const devs = g.devices || [], max = g.maxDevices || 2;
    if (devs.indexOf(deviceId()) < 0 && devs.length >= max) return 'Tài khoản đã dùng trên đủ ' + max + ' thiết bị. Hãy nhờ tài khoản chính gỡ bớt thiết bị.';
    return '';
  }

  async function useGrant(gid, silent) {
    let g = null;
    try { const s = await doc('grants/' + gid).get(); g = s.exists ? s.data() : null; }
    catch (e) { if (!silent) showLogin('Chưa kết nối được máy chủ. Kiểm tra mạng rồi thử lại.', true); return false; }
    const why = grantProblem(g);
    if (why) { if (!silent || g) showLogin(why, true); ls.set('pw_gid', null); return false; }
    const dev = deviceId();
    if ((g.devices || []).indexOf(dev) < 0) {
      try { await doc('grants/' + gid).update({ devices: (g.devices || []).concat([dev]) }); g.devices = (g.devices || []).concat([dev]); }
      catch (e) { showLogin('Chưa ghi nhận được thiết bị này. Hãy thử lại.', true); return false; }
    }
    S.role = 'sub'; S.gid = gid; S.grant = g;
    ls.set('pw_gid', S.remember === false ? null : gid);
    enterSub();
    S.unsub.push(doc('grants/' + gid).onSnapshot(s => {
      if (S.gid !== gid) return;
      S.grant = s.exists ? s.data() : null;
      const p = S.grant ? grantProblem(S.grant) : 'Mật khẩu tài khoản đã được đổi hoặc tài khoản đã bị xoá. Hãy đăng nhập lại.';
      if (p) lockNow(p); else applyPerms();
    }, () => { }));
    return true;
  }
  function lockNow(msg) {
    if (S.role !== 'sub') return;
    sendStatus('Bị đăng xuất: ' + msg.slice(0, 50), true);
    S.unsub.forEach(f => { try { f(); } catch (e) { /* bỏ qua */ } }); S.unsub = [];
    S.role = null; S.gid = null; S.grant = null; S.blob = null; ls.set('pw_gid', null);
    showLogin(msg, true);
  }

  const fails = () => ls.get('pw_fail', { n: 0, t: 0 });
  $('loginForm').addEventListener('submit', async e => {
    e.preventDefault();
    const f = fails();
    if (f.n >= 5 && Date.now() - f.t < 60000) return showLogin('Bạn nhập sai nhiều lần. Hãy đợi 1 phút rồi thử lại.', true);
    const u = normUser($('lgUser').value), p = $('lgPass').value;
    if (u.length < 3 || p.length < 6) return showLogin('Tên đăng nhập ít nhất 3 ký tự, mật khẩu ít nhất 6 ký tự.', true);
    const remember = $('lgRemember').checked;
    $('lgBtn').disabled = true; $('lockMsg').textContent = 'Đang kiểm tra…'; $('lockMsg').className = 'msg';
    try {
      if (u === OWNER) {
        await auth.setPersistence(remember ? firebase.auth.Auth.Persistence.LOCAL : firebase.auth.Auth.Persistence.SESSION);
        if (setupMode) {
          if (p !== $('lgPass2').value) { showLogin('Hai lần nhập mật khẩu chưa giống nhau.', true); return; }
          try { await auth.createUserWithEmailAndPassword(OWNER_EMAIL, p); setupMode = false; }
          catch (err) {
            if (err && err.code === 'auth/email-already-in-use') { setupMode = false; showLogin('Tài khoản chính đã có mật khẩu. Hãy đăng nhập.', true); }
            else showLogin('Chưa tạo được: ' + (err && err.code === 'auth/weak-password' ? 'mật khẩu quá ngắn.' : 'hãy thử lại.'), true);
          }
          return;
        }
        try { await auth.signInWithEmailAndPassword(OWNER_EMAIL, p); ls.set('pw_fail', null); }
        catch (err) { ls.set('pw_fail', { n: f.n + 1, t: Date.now() }); showLogin(err && err.code === 'auth/too-many-requests' ? 'Đăng nhập sai quá nhiều lần, hãy thử lại sau ít phút.' : 'Tên đăng nhập hoặc mật khẩu không đúng.', true); }
        return;
      }
      S.remember = remember;
      const gid = await credId(u, p);
      const ok = await useGrant(gid, false);
      if (ok) ls.set('pw_fail', null);
      else if (/không đúng/.test($('lockMsg').textContent)) ls.set('pw_fail', { n: f.n + 1, t: Date.now() });
    } finally { $('lgBtn').disabled = false; }
  });

  $('logoutBtn').addEventListener('click', async () => {
    if (S.role === 'owner') { S.unsub.forEach(f => f()); S.unsub = []; S.role = null; await auth.signOut(); showLogin('Đã đăng xuất.'); return; }
    await logEv('logout');
    sendStatus('Đã đăng xuất', true);
    S.unsub.forEach(f => f()); S.unsub = [];
    S.role = null; S.gid = null; S.grant = null; S.blob = null; ls.set('pw_gid', null);
    showLogin('Đã đăng xuất.');
  });

  /* ================= vào ứng dụng ================= */
  function enterCommon() {
    show('gate', false); show('lock', false); show('appMain', true); show('who', true);
    show('done', false); show('pv', false); show('pvNote', false);
    PdfWord.ready().catch(() => { });
  }
  function enterOwner() {
    enterCommon();
    show('tabs', true);
    $('whoDot').textContent = 'C'; $('whoName').textContent = 'Tài khoản chính'; $('whoSub').textContent = OWNER + ' · toàn quyền';
    if (!$('nPass').value) $('nPass').value = newPass();
    applyPerms();
    S.unsub.push(col('grants').onSnapshot(s => { S.grants = {}; s.docs.forEach(d => { S.grants[d.id] = d.data(); }); renderAccounts(); }, () => { }));
    S.unsub.push(col('accounts').onSnapshot(s => { S.accounts = {}; s.docs.forEach(d => { S.accounts[d.id] = d.data(); }); renderAccounts(); }, () => { }));
    S.unsub.push(col('status').onSnapshot(s => { S.status = {}; s.docs.forEach(d => { S.status[d.id] = d.data(); }); renderAccounts(); }, () => { }));
    clearInterval(S.tick); S.tick = setInterval(renderAccounts, 30000);
  }
  function enterSub() {
    enterCommon();
    show('tabs', false); show('tab-admin', false); show('tab-conv', true); show('res', true);
    $('whoDot').textContent = 'P'; $('whoName').textContent = 'Tài khoản phụ';
    applyPerms();
    logEv('open', { n: deviceName() });
    sendStatus('Đang mở ứng dụng');
    flushQueue();
  }

  function perms() {
    if (S.role === 'owner') return { smart: true, layout: true, ocr: true, dl: true, perDay: Infinity, maxPages: Infinity };
    const p = (S.grant && S.grant.perms) || {};
    return { smart: p.smart !== false, layout: p.layout !== false, ocr: p.ocr !== false, dl: p.dl !== false, perDay: p.perDay || 20, maxPages: p.maxPages || 30 };
  }
  const usedToday = () => S.role === 'sub' ? ls.get('pw_use_' + S.gid + '_' + today(), 0) : 0;
  function applyPerms() {
    const P = perms();
    $('mSmart').disabled = !P.smart; $('mLines').disabled = !P.smart; $('mLayout').disabled = !P.layout;
    if (!P.smart && P.layout) $('mLayout').checked = true;
    if (!P.layout && P.smart && $('mLayout').checked) $('mLines').checked = true;
    $('ocr').disabled = !P.ocr; if (!P.ocr) $('ocr').checked = false;
    if (S.role === 'sub' && S.grant) {
      $('whoSub').textContent = 'Hạn đến ' + fmtDate(S.grant.exp) + ' (còn ' + daysLeft(S.grant.exp) + ' ngày)';
      $('quota').textContent = 'Hôm nay đã dùng ' + usedToday() + '/' + P.perDay + ' lượt · tối đa ' + P.maxPages + ' trang mỗi file' + (P.dl ? '' : ' · không được tải file');
    } else $('quota').textContent = '';
    updateGo();
  }
  function updateGo() { $('goBtn').disabled = !S.buf || S.busy || (!perms().smart && !perms().layout); }

  $('tabs').addEventListener('click', e => {
    const b = e.target.closest('button[data-tab]'); if (!b || S.role !== 'owner') return;
    for (const x of $('tabs').querySelectorAll('button')) x.setAttribute('aria-selected', x === b);
    const admin = b.dataset.tab === 'admin';
    show('tab-admin', admin); show('tab-conv', !admin); show('res', !admin);
  });

  /* ================= nhật ký và trạng thái (tài khoản phụ) ================= */
  async function writeEv(gid, ev) {
    const id = String(ev.i).replace(/[^a-z0-9]/gi, '').slice(0, 40);
    await doc('logs/' + gid + '/ev/' + id).set({ t: ev.t, a: ev.a, f: ev.f || '', p: ev.p || 0, n: ev.n || '', d: ev.d || '' });
  }
  async function logEv(a, extra) {
    if (S.role !== 'sub' || !S.gid) return;
    const ev = Object.assign({ i: Date.now().toString(36) + Math.random().toString(36).slice(2, 7), t: Date.now(), a, d: deviceName() }, extra || {});
    ev.f = String(ev.f || '').slice(0, 80); ev.n = String(ev.n || '').slice(0, 80);
    try { await writeEv(S.gid, ev); return true; }
    catch (e) {
      if (e && e.code === 'permission-denied') return false;
      const k = 'pw_q_' + S.gid, q = ls.get(k, []); q.push(ev); while (q.length > 40) q.shift(); ls.set(k, q);
      return true;
    }
  }
  async function flushQueue() {
    if (S.role !== 'sub') return;
    const k = 'pw_q_' + S.gid, q = ls.get(k, []);
    if (!q.length) return;
    const left = [];
    for (const ev of q) { try { await writeEv(S.gid, ev); } catch (e) { left.push(ev); } }
    ls.set(k, left.length ? left : null);
  }
  let lastStatus = 0;
  function sendStatus(st, force) {
    if (st) S.status = st;
    if (S.role !== 'sub' || !S.gid) return;
    if (!force && Date.now() - lastStatus < 4000) { clearTimeout(S.stTimer); S.stTimer = setTimeout(() => sendStatus(null, true), 4000); return; }
    lastStatus = Date.now();
    doc('status/' + S.gid).set({ st: String(S.status || '').slice(0, 90), t: Date.now(), d: deviceName(), hidden: document.hidden }).catch(() => { });
  }
  setInterval(() => { if (S.role === 'sub' && !document.hidden) { sendStatus(null, true); flushQueue(); } }, 60000);
  document.addEventListener('visibilitychange', () => { if (S.role === 'sub') sendStatus(document.hidden ? 'Đã chuyển sang ứng dụng khác' : (S.busy ? S.status : 'Đang mở ứng dụng'), true); });
  window.addEventListener('pagehide', () => { if (S.role === 'sub') sendStatus('Đã đóng ứng dụng', true); });

  /* ================= tạo và quản lý tài khoản phụ ================= */
  $('newForm').addEventListener('submit', async e => {
    e.preventDefault();
    const label = $('nLabel').value.trim(), user = normUser($('nUser').value), pass = $('nPass').value.trim();
    const msg = $('newMsg'); msg.textContent = ''; msg.className = 'msg';
    if (!label) return;
    if (user.length < 3) { msg.textContent = 'Tên đăng nhập ít nhất 3 ký tự, chỉ gồm chữ không dấu, số, dấu chấm hoặc gạch.'; msg.className = 'msg err'; return; }
    if (pass.length < 6) { msg.textContent = 'Mật khẩu ít nhất 6 ký tự.'; msg.className = 'msg err'; return; }
    if (user === OWNER || Object.values(S.accounts).some(a => a.username === user)) { msg.textContent = 'Tên đăng nhập "' + user + '" đã có, hãy chọn tên khác.'; msg.className = 'msg err'; return; }
    const months = +$('nMonths').value, now = Date.now();
    $('newBtn').disabled = true;
    try {
      const gid = await credId(user, pass);
      await doc('grants/' + gid).set({
        exp: addMonths(now, months), months, created: now, locked: false, devices: [], maxDevices: Math.max(1, +$('nDevices').value || 2),
        perms: { smart: $('pSmart').checked, layout: $('pLayout').checked, ocr: $('pOcr').checked, dl: $('pDl').checked, perDay: Math.max(1, +$('nPerDay').value || 20), maxPages: Math.max(1, +$('nMaxPages').value || 30) }
      });
      await doc('accounts/' + gid).set({ label, username: user, password: pass, created: now });
      $('ncName').textContent = label; $('ncCode').textContent = 'Tên đăng nhập: ' + user + '\nMật khẩu: ' + pass; show('newCode', true);
      $('newForm').reset(); $('nPass').value = newPass();
    } catch (err) { msg.textContent = 'Không lưu được, hãy kiểm tra mạng rồi thử lại.'; msg.className = 'msg err'; }
    $('newBtn').disabled = false;
  });
  const link = () => location.href.split('#')[0].split('?')[0];
  $('ncCopy').addEventListener('click', () => copyText($('ncCode').textContent + '\nĐịa chỉ: ' + link(), $('ncCopy')));
  function copyText(t, btn) {
    const old = btn.textContent;
    Promise.resolve(navigator.clipboard && navigator.clipboard.writeText(t)).then(() => { btn.textContent = 'Đã sao chép'; }, () => { btn.textContent = 'Hãy chọn và chép tay'; })
      .finally(() => setTimeout(() => { btn.textContent = old; }, 1600));
  }
  $('adminPwForm').addEventListener('submit', async e => {
    e.preventDefault();
    const p = $('apNew').value, msg = $('apMsg');
    if (p.length < 6 || p !== $('apNew2').value) { msg.textContent = 'Mật khẩu ít nhất 6 ký tự và hai lần nhập phải giống nhau.'; msg.className = 'msg err'; return; }
    try { await auth.currentUser.updatePassword(p); $('adminPwForm').reset(); msg.textContent = 'Đã đổi mật khẩu.'; msg.className = 'msg ok'; }
    catch (err) { msg.textContent = err && err.code === 'auth/requires-recent-login' ? 'Vì an toàn, hãy đăng xuất, đăng nhập lại rồi đổi mật khẩu.' : 'Chưa đổi được, hãy thử lại.'; msg.className = 'msg err'; }
  });

  function statusOf(g) {
    if (!g) return ['Thiếu dữ liệu', 'bad'];
    if (g.locked) return ['Bị khoá', 'bad'];
    if (Date.now() > g.exp) return ['Hết hạn', 'bad'];
    if (!(g.devices || []).length) return ['Chưa đăng nhập', 'wait'];
    return ['Đang hoạt động', 'on'];
  }
  function renderAccounts() {
    if (S.role !== 'owner') return;
    const ids = Object.keys(S.accounts).sort((a, b) => (S.accounts[b].created || 0) - (S.accounts[a].created || 0));
    $('accTitle').textContent = 'Tài khoản phụ (' + ids.length + ')';
    if (!ids.length) { $('accList').innerHTML = '<div class="empty">Chưa có tài khoản phụ nào. Tạo tài khoản ở khung bên cạnh.</div>'; return; }
    if (document.activeElement && document.activeElement.closest('.ed')) return;
    $('accList').innerHTML = ids.map(id => {
      const a = S.accounts[id], g = S.grants[id], [stTxt, stCls] = statusOf(g), st = S.status[id];
      const P = (g && g.perms) || {};
      const permTxt = [P.smart !== false && 'Chữ & công thức', P.layout !== false && 'Bố cục', P.ocr !== false && 'OCR', P.dl !== false && 'Tải file'].filter(Boolean).join(', ') || 'Không có quyền nào';
      const online = st && Date.now() - st.t < 150000 && !/^Đã (đóng|đăng xuất)|^Bị đăng xuất/.test(st.st);
      const live = online ? '<div class="live now"><i></i><span><b>Đang trực tuyến</b> (' + esc(st.d) + '): ' + esc(st.st) + '</span></div>'
        : '<div class="live"><i></i><span>' + (st ? 'Lần cuối ' + fmtTime(st.t) + ': ' + esc(st.st) : 'Chưa thấy đăng nhập') + '</span></div>';
      const left = g ? daysLeft(g.exp) : 0;
      return '<div class="acc" data-id="' + id + '"><div class="acc-h"><b>' + esc(a.label) + '</b><span class="st off">' + esc(a.username) + '</span><span class="st ' + stCls + '">' + stTxt + '</span></div>' + live +
        '<div class="meta"><span>Hạn: ' + (g ? fmtDate(g.exp) + (left > 0 ? ' (còn ' + left + ' ngày)' : '') : '—') + '</span><span>Quyền: ' + permTxt + '</span><span>' + (P.perDay || 20) + ' lượt/ngày · ' + (P.maxPages || 30) + ' trang/file</span><span>Thiết bị: ' + ((g && g.devices) || []).length + '/' + ((g && g.maxDevices) || 2) + '</span></div>' +
        (S.showCode[id] ? '<div class="newcode" style="margin-top:10px"><code>Tên đăng nhập: ' + esc(a.username) + '\nMật khẩu: ' + esc(a.password) + '</code><button class="btn ghost" type="button" data-act="copy">Sao chép</button></div>' : '') +
        '<div class="acts">' +
        '<button type="button" data-act="log">' + (S.openLog === id ? 'Ẩn nhật ký' : 'Nhật ký') + '</button>' +
        '<button type="button" data-act="edit">' + (S.openEdit === id ? 'Đóng' : 'Gia hạn / sửa quyền') + '</button>' +
        '<button type="button" data-act="lock">' + (g && g.locked ? 'Mở khoá' : 'Khoá') + '</button>' +
        '<button type="button" data-act="code">' + (S.showCode[id] ? 'Ẩn mật khẩu' : 'Xem đăng nhập') + '</button>' +
        '<button type="button" data-act="reset">' + (S.resetArm === id ? 'Bấm lần nữa để tạo mật khẩu mới' : 'Đổi mật khẩu') + '</button>' +
        (g && (g.devices || []).length ? '<button type="button" data-act="unbind">Gỡ thiết bị</button>' : '') +
        '<button type="button" data-act="del" class="danger">' + (S.delArm === id ? 'Bấm lần nữa để xoá' : 'Xoá') + '</button></div>' +
        (S.openEdit === id ? editForm(g) : '') +
        (S.openLog === id ? '<div class="log" id="log-' + id + '"><div class="empty">Đang tải nhật ký…</div></div>' : '') + '</div>';
    }).join('');
    if (S.openLog) loadLog(S.openLog);
  }
  function editForm(g) {
    const P = (g && g.perms) || {};
    const ck = (k, t) => '<label class="chk"><input type="checkbox" data-p="' + k + '"' + (P[k] !== false ? ' checked' : '') + '><span>' + t + '</span></label>';
    return '<div class="ed"><label class="fld">Gia hạn thêm<select data-f="ext"><option value="0">Không gia hạn</option><option value="1">1 tháng</option><option value="2">2 tháng</option><option value="3">3 tháng</option><option value="6">6 tháng</option><option value="12">1 năm</option></select></label>' +
      '<label class="fld">Lượt mỗi ngày<input type="number" min="1" max="500" data-f="perDay" value="' + (P.perDay || 20) + '"></label>' +
      '<label class="fld">Trang tối đa mỗi file<input type="number" min="1" max="500" data-f="maxPages" value="' + (P.maxPages || 30) + '"></label>' +
      '<label class="fld">Số thiết bị tối đa<input type="number" min="1" max="10" data-f="maxDevices" value="' + ((g && g.maxDevices) || 2) + '"></label>' +
      ck('smart', 'Chữ và công thức') + ck('layout', 'Giữ nguyên bố cục') + ck('ocr', 'OCR trang scan') + ck('dl', 'Tải file Word') +
      '<button class="btn full" type="button" data-act="save">Lưu thay đổi</button></div>';
  }

  async function moveLogs(from, to) {
    try {
      const s = await col('logs/' + from + '/ev').limit(500).get();
      for (const d of s.docs) { if (to) await doc('logs/' + to + '/ev/' + d.id).set(d.data()); await doc('logs/' + from + '/ev/' + d.id).delete(); }
    } catch (e) { /* bỏ qua */ }
  }
  $('accList').addEventListener('click', async e => {
    const b = e.target.closest('button[data-act]'); if (!b) return;
    const card = b.closest('.acc'), id = card.dataset.id, act = b.dataset.act, g = S.grants[id], a = S.accounts[id];
    if (act !== 'del') S.delArm = null;
    if (act !== 'reset') S.resetArm = null;
    if (act === 'log') { S.openLog = S.openLog === id ? null : id; renderAccounts(); }
    else if (act === 'edit') { S.openEdit = S.openEdit === id ? null : id; renderAccounts(); }
    else if (act === 'code') { S.showCode[id] = !S.showCode[id]; renderAccounts(); }
    else if (act === 'copy') copyText('Tên đăng nhập: ' + a.username + '\nMật khẩu: ' + a.password + '\nĐịa chỉ: ' + link(), b);
    else if (act === 'lock' && g) { b.disabled = true; await doc('grants/' + id).update({ locked: !g.locked }).catch(() => { }); }
    else if (act === 'unbind' && g) { await doc('grants/' + id).update({ devices: [] }).catch(() => { }); }
    else if (act === 'reset' && g) {
      if (S.resetArm !== id) { S.resetArm = id; renderAccounts(); return; }
      S.resetArm = null;
      const pass = newPass(), nid = await credId(a.username, pass);
      try {
        await doc('grants/' + nid).set(Object.assign({}, g, { devices: [] }));
        await doc('accounts/' + nid).set(Object.assign({}, a, { password: pass }));
        await doc('grants/' + id).delete(); await doc('accounts/' + id).delete();
        await moveLogs(id, nid);
        await doc('status/' + id).delete().catch(() => { });
        S.showCode[nid] = true; if (S.openLog === id) S.openLog = nid; S.openEdit = null;
      } catch (err) { /* thử lại */ }
    } else if (act === 'del') {
      if (S.delArm !== id) { S.delArm = id; renderAccounts(); return; }
      S.delArm = null;
      await doc('grants/' + id).delete().catch(() => { });
      await doc('accounts/' + id).delete().catch(() => { });
      await doc('status/' + id).delete().catch(() => { });
      await moveLogs(id, null);
    } else if (act === 'save' && g) {
      const ed = card.querySelector('.ed');
      const perms = Object.assign({}, g.perms);
      ed.querySelectorAll('[data-p]').forEach(c => { perms[c.dataset.p] = c.checked; });
      perms.perDay = Math.max(1, +ed.querySelector('[data-f=perDay]').value || 20);
      perms.maxPages = Math.max(1, +ed.querySelector('[data-f=maxPages]').value || 30);
      const upd = { perms, maxDevices: Math.max(1, +ed.querySelector('[data-f=maxDevices]').value || 2) };
      const ext = +ed.querySelector('[data-f=ext]').value;
      if (ext) upd.exp = addMonths(Math.max(g.exp, Date.now()), ext);
      b.disabled = true; b.textContent = 'Đang lưu…';
      await doc('grants/' + id).update(upd).catch(() => { });
      S.openEdit = null; if (document.activeElement) document.activeElement.blur(); renderAccounts();
    }
  });

  const logCache = {};
  async function loadLog(id) {
    const box = $('log-' + id); if (!box) return;
    let rows; const c = logCache[id];
    if (c && Date.now() - c.t < 15000) rows = c.rows;
    else {
      try { const s = await col('logs/' + id + '/ev').orderBy('t', 'desc').limit(100).get(); rows = s.docs.map(d => d.data()); logCache[id] = { rows, t: Date.now() }; }
      catch (e) { box.innerHTML = '<div class="empty">Chưa tải được nhật ký.</div>'; return; }
    }
    const b2 = $('log-' + id); if (!b2) return;
    if (!rows.length) { b2.innerHTML = '<div class="empty">Chưa có hoạt động nào.</div>'; return; }
    b2.innerHTML = '<div class="scroll"><table><thead><tr><th>Thời gian</th><th>Việc làm</th><th>File</th><th>Trang</th><th>Thiết bị</th></tr></thead><tbody>' +
      rows.map(r => '<tr><td>' + fmtTime(r.t) + '</td><td>' + esc(ACT[r.a] || r.a) + (r.n && r.a !== 'open' ? ' · ' + esc(r.n) : '') + '</td><td>' + esc(r.f || '') + '</td><td>' + (r.p || '') + '</td><td>' + esc(r.d || '') + '</td></tr>').join('') + '</tbody></table></div>';
  }

  /* ================= chuyển đổi ================= */
  const drop = $('drop');
  ['dragenter', 'dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(t => drop.addEventListener(t, () => drop.classList.remove('over')));
  drop.addEventListener('drop', e => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) pick(f); });
  $('fileIn').addEventListener('change', e => { const f = e.target.files[0]; if (f) pick(f); e.target.value = ''; });

  async function pick(f) {
    if (S.busy) return;
    if (!/\.pdf$/i.test(f.name) && f.type !== 'application/pdf') { $('dropTitle').textContent = 'Hãy chọn file đuôi .pdf'; return; }
    S.file = f; S.buf = null; S.pages = 0;
    show('fileBox', true); $('fileName').textContent = f.name; $('filePages').textContent = ' · đang đọc…';
    $('dropTitle').textContent = 'Đã chọn file'; $('dropHint').textContent = 'Chạm để đổi file khác';
    show('done', false); show('pv', false); show('pvNote', false);
    try {
      S.buf = await f.arrayBuffer();
      S.pages = await PdfWord.pageCount(S.buf.slice(0));
      $('filePages').textContent = ' · ' + S.pages + ' trang';
      logEv('file', { f: f.name, p: S.pages });
    } catch (e) {
      S.buf = null;
      $('filePages').textContent = /password/i.test(String(e && e.name)) ? ' · file có mật khẩu, chưa mở được' : ' · không đọc được file này';
    }
    updateGo();
  }
  function outName() {
    const base = (S.file ? S.file.name : 'tai-lieu').replace(/\.pdf$/i, '').replace(/[^\p{L}\p{N} ._-]+/gu, ' ').replace(/\s+/g, ' ').trim() || 'tai-lieu';
    return base + '.docx';
  }

  $('optForm').addEventListener('submit', async e => {
    e.preventDefault();
    if (!S.buf || S.busy) return;
    const P = perms();
    const mode = document.querySelector('input[name=mode]:checked').value;
    const fname = S.file.name;
    const total = Math.min(S.pages, isFinite(P.maxPages) ? P.maxPages : S.pages);
    if (S.role === 'sub') {
      const why = grantProblem(S.grant); if (why) return lockNow(why);
      if (usedToday() >= P.perDay) { $('quota').textContent = 'Bạn đã dùng hết ' + P.perDay + ' lượt hôm nay. Hãy quay lại vào ngày mai.'; logEv('denied', { n: 'Hết lượt trong ngày' }); return; }
      // máy chủ kiểm tra hạn dùng và khoá trước khi cho chuyển
      const ok = await logEv('start', { f: fname, p: total, n: mode === 'layout' ? 'Ảnh nguyên trang' : mode === 'lines' ? 'Giống bản gốc' : 'Gộp thành đoạn' });
      if (!ok) return lockNow('Tài khoản không còn hiệu lực (hết hạn hoặc bị khoá).');
    }
    if ((mode !== 'layout' && !P.smart) || (mode === 'layout' && !P.layout)) return;
    const opt = { mode, ocr: $('ocr').checked && P.ocr, pageBreak: $('pageBreak').checked, font: $('font').value, size: +$('size').value || 0, maxPages: isFinite(P.maxPages) ? P.maxPages : 0 };
    S.busy = true; updateGo();
    show('prog', true); show('done', false); show('pv', false); show('pvNote', false);
    $('progText').textContent = 'Đang chuẩn bị…'; $('progBar').style.width = '2%';
    const t0 = Date.now();
    sendStatus('Đang chuyển "' + fname + '"', true);
    let lastPage = 0;
    try {
      const res = await PdfWord.analyze(S.buf.slice(0), opt, (msg, frac, page) => {
        $('progText').textContent = msg; if (frac != null) $('progBar').style.width = Math.max(2, Math.round(frac * 92)) + '%';
        if (page && page !== lastPage) { lastPage = page; sendStatus('Đang chuyển "' + fname + '" – trang ' + page + '/' + total); }
      });
      $('progText').textContent = 'Đang tạo file Word…'; $('progBar').style.width = '96%';
      S.blob = await PdfWord.buildDocx(res, opt);
      show('prog', false);
      const st = res.stats;
      $('doneTitle').textContent = 'Đã chuyển xong ' + st.pages + ' trang' + (st.total > st.pages ? ' (trên ' + st.total + ')' : '');
      const chips = [['Phân số', st.frac], ['Căn thức', st.rad], ['Bảng', st.table], ['Hình/ảnh', st.img], ['Trang scan', st.scan]].filter(c => c[1]);
      $('chips').innerHTML = chips.map(c => '<span><b>' + c[1] + '</b> ' + c[0].toLowerCase() + '</span>').join('') +
        '<span>' + Math.max(1, Math.round((Date.now() - t0) / 1000)) + ' giây</span>' +
        (st.total > st.pages ? '<span>Tài khoản giới hạn ' + st.pages + ' trang mỗi file</span>' : '') +
        (st.ocrFail ? '<span>' + st.ocrFail + ' trang scan chưa nhận dạng được chữ, đã giữ dạng ảnh</span>' : '');
      $('dlBtn').disabled = !P.dl; $('dlBtn').textContent = P.dl ? 'Tải file Word (.docx)' : 'Không có quyền tải file';
      $('dlMsg').textContent = ''; $('dlMsg').className = 'msg';
      show('done', true);
      $('pv').innerHTML = PdfWord.preview(res, 5); show('pv', true); show('pvNote', true);
      if (S.role === 'sub') ls.set('pw_use_' + S.gid + '_' + today(), usedToday() + 1);
      logEv('done', { f: fname, p: st.pages, n: [st.frac && st.frac + ' phân số', st.rad && st.rad + ' căn', st.table && st.table + ' bảng', st.img && st.img + ' ảnh'].filter(Boolean).join(', ') });
      applyPerms();
    } catch (err) {
      show('prog', false); $('chips').innerHTML = ''; $('dlMsg').textContent = '';
      $('doneTitle').textContent = 'Chưa chuyển được: ' + (err && err.message ? err.message : 'lỗi không rõ');
      $('dlBtn').disabled = true; show('done', true);
      logEv('error', { f: fname, n: String(err && err.message || '') });
    }
    S.busy = false; updateGo();
    sendStatus('Đang mở ứng dụng', true);
  });

  $('dlBtn').addEventListener('click', async () => {
    if (!S.blob) return;
    if (S.role === 'sub') {
      const why = grantProblem(S.grant); if (why) return lockNow(why);
      if (!perms().dl) return;
      const ok = await logEv('download', { f: outName() });
      if (!ok) return lockNow('Tài khoản không còn hiệu lực (hết hạn hoặc bị khoá).');
    }
    const name = outName(), msg = $('dlMsg');
    try {
      const url = URL.createObjectURL(S.blob);
      const a = document.createElement('a'); a.href = url; a.download = name;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
      msg.textContent = 'Đã tải "' + name + '". Mở thư mục Tải xuống (Downloads) để xem.'; msg.className = 'msg ok';
    } catch (e) { msg.textContent = 'Trình duyệt chặn tải file.'; msg.className = 'msg err'; }
  });

  setInterval(() => { if (S.role === 'sub' && S.grant) { const p = grantProblem(S.grant); if (p) lockNow(p); else applyPerms(); } }, 60000);

  /* ================= cài như ứng dụng ================= */
  let installEvt = null;
  window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; show('installBtn', true); });
  $('installBtn').addEventListener('click', async () => { if (!installEvt) return; installEvt.prompt(); await installEvt.userChoice.catch(() => { }); installEvt = null; show('installBtn', false); });
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });

  boot().catch(() => denyAll('Không khởi động được', 'Hãy tải lại trang. Nếu vẫn lỗi, kiểm tra kết nối mạng.'));
}
