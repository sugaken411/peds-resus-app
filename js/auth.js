// アカウント（ログイン・登録・確認メール・パスワード再設定）。全ページ共通。
// mode 'gas': スプレッドシートとGASで管理（GAS の auth_* 。パスワードはGASでソルト＋ペッパー＋繰り返しハッシュ）。
// mode 'firebase': Firebase Authentication に任せる（後で切り替える用。使い方は同じ）。
// どちらでも GAS にはログインのトークンだけを送り、GAS が本物か確かめる。
// 使い方: js/auth-config.js → js/auth.js の順に読み込み、
//   Auth.mount(要素)            … ログイン状態のボタンを出す
//   Auth.getToken()             … Promise<IDトークン>（未ログインなら ''）
//   Auth.onChange(fn)           … ログイン状態が変わったら fn(user|null)
//   Auth.open('理由の文')       … ログイン画面を開く
// AUTH_CONFIG.apiKey が空なら Auth.enabled=false で、何も出さない。
(function () {
  var SDK = 'https://www.gstatic.com/firebasejs/13.5.1/';
  var cfg = window.AUTH_CONFIG || {};
  var MODE = cfg.mode || (cfg.apiKey ? 'firebase' : '');
  var enabled = MODE === 'gas' ? !!cfg.gasUrl : MODE === 'firebase' ? !!(cfg.authDomain && cfg.projectId && (cfg.apiKey || cfg.gasUrl)) : false;
  var GAS_KEY = 'pocket_auth_v1';
  var fb = null, auth = null, user = null, listeners = [], mounts = [], loading = null, readyResolve;
  var ready = new Promise(function (r) { readyResolve = r; });
  if (!enabled) readyResolve(null);

  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  var MSG = {
    'auth/invalid-email': 'メールアドレスの形が正しくありません',
    'auth/missing-password': 'パスワードを入れてください',
    'auth/weak-password': 'パスワードが短すぎます（8文字以上）',
    'auth/email-already-in-use': 'このメールアドレスはすでに登録されています。ログインしてください',
    'auth/invalid-credential': 'メールアドレスかパスワードが違います',
    'auth/wrong-password': 'メールアドレスかパスワードが違います',
    'auth/user-not-found': 'メールアドレスかパスワードが違います',
    'auth/user-disabled': 'このアカウントは止められています',
    'auth/too-many-requests': '試した回数が多いので、しばらく待ってからお試しください',
    'auth/network-request-failed': '通信できませんでした。電波を確認してください',
    'auth/password-does-not-meet-requirements': 'パスワードの条件を満たしていません（英字と数字を混ぜて8文字以上）'
  };
  function msgOf(e) { return MSG[e && e.code] || ('うまくいきませんでした（' + ((e && e.code) || e) + '）'); }

  // ---------- GAS（シート）でのアカウント ----------
  function gasPost(body) {
    return fetch(cfg.gasUrl, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) })
      .then(function (r) { return r.json(); });
  }
  function gasSaved() { try { var a = JSON.parse(localStorage.getItem(GAS_KEY) || 'null'); return a && a.token && a.exp > Date.now() ? a : null; } catch (e) { return null; } }
  function gasSet(res) {
    if (res) { try { localStorage.setItem(GAS_KEY, JSON.stringify({ token: res.token, email: res.email, name: res.name || '', exp: res.exp, role: res.role || '' })); } catch (e) { } }
    else { try { localStorage.removeItem(GAS_KEY); } catch (e) { } }
    var a = gasSaved();
    user = a ? { uid: a.email, email: a.email, emailVerified: true, name: a.name, role: a.role } : null;
    readyResolve(user); render(); listeners.forEach(function (fn) { try { fn(user); } catch (e) { } });
  }
  // サーバーの設定（メールで登録するか・振り返りがログイン必須か）。5分だけ覚える
  var flags = null;
  function gasFlags() {
    if (MODE !== 'gas') return Promise.resolve({});
    try { var c = JSON.parse(sessionStorage.getItem('auth_flags_v1') || 'null'); if (c && Date.now() - c.t < 300000) { flags = c; return Promise.resolve(c); } } catch (e) { }
    return gasPost({ action: 'auth_config' }).then(function (r) {
      flags = { accountMail: !!(r && r.accountMail), reviewLogin: !!(r && r.reviewLogin), t: Date.now() };
      try { sessionStorage.setItem('auth_flags_v1', JSON.stringify(flags)); } catch (e) { }
      return flags;
    }).catch(function () { return flags || { accountMail: false, reviewLogin: false }; });
  }
  // 登録のプロフィール（所属・職種は一覧から選び、「その他」なら入力）
  var DEPTS = ['救急科', '小児科', '救急外来', 'ICU', '病棟', '手術室', '薬剤部', '臨床工学', '院外（救急隊など）'];
  var JOBS = ['医師', '研修医', '看護師', '救急救命士', '薬剤師', '臨床工学技士', '診療放射線技師', '臨床検査技師'];
  function pick(id, label, opts) {
    return '<label>' + label + '</label><select id="' + id + '"><option value="">選んでください</option>' + opts.map(function (o) { return '<option>' + esc(o) + '</option>'; }).join('') + '<option value="__other">その他（入力する）</option></select>' +
      '<input id="' + id + '-o" type="text" maxlength="40" placeholder="' + label + 'を入力" style="display:none;margin-top:6px">';
  }
  function profileHtml(px) {
    return '<div style="display:flex;gap:8px"><div style="flex:1"><label>姓</label><input id="' + px + '-sei" type="text" maxlength="20" autocomplete="family-name"></div><div style="flex:1"><label>名</label><input id="' + px + '-mei" type="text" maxlength="20" autocomplete="given-name"></div></div>' +
      pick(px + '-dept', '所属（診療科・部署）', DEPTS) + pick(px + '-job', '職種', JOBS);
  }
  function bindProfile(root, px) {
    ['dept', 'job'].forEach(function (k) {
      var sel = root.querySelector('#' + px + '-' + k), o = root.querySelector('#' + px + '-' + k + '-o');
      if (sel && o) sel.onchange = function () { o.style.display = sel.value === '__other' ? 'block' : 'none'; if (sel.value === '__other') o.focus(); };
    });
  }
  function readProfile(root, px) {
    function v(id) { var el = root.querySelector('#' + id); return el ? el.value.trim() : ''; }
    function sel(k) { var x = v(px + '-' + k); return x === '__other' ? v(px + '-' + k + '-o') : x; }
    var pr = { sei: v(px + '-sei'), mei: v(px + '-mei'), dept: sel('dept'), job: sel('job') };
    if (!pr.sei || !pr.mei) return { error: '姓と名を入れてください' };
    if (!pr.dept) return { error: '所属を選んでください（「その他」なら入力してください）' };
    if (!pr.job) return { error: '職種を選んでください（「その他」なら入力してください）' };
    return pr;
  }
  function pwBad(pass) { return pass.length < 8 || !/[A-Za-z]/.test(pass) || !/[0-9]/.test(pass); }

  var gasApi = {
    login: function (email, pass) { return gasPost({ action: 'auth_login', email: email, password: pass }).then(function (r) { if (r.status !== 'success') throw { code: r.code, message: r.message }; gasSet(r); }); },
    signup: function (email, pass, prof) { var b = { action: 'auth_register', email: email, password: pass }; if (prof && typeof prof === 'object') { b.sei = prof.sei; b.mei = prof.mei; b.dept = prof.dept; b.job = prof.job; } else b.name = prof || ''; return gasPost(b).then(function (r) { if (r.status !== 'success') throw { message: r.message }; return r; }); },
    // メールから始める登録: ① メールアドレスを送る ② メールのリンク（account.html#signup=）から残りを送る
    signupStart: function (email) { return gasPost({ action: 'auth_signup_start', email: email }).then(function (r) { if (r.status !== 'success') throw { message: r.message }; return r; }); },
    signupComplete: function (tok, prof, pass) { return gasPost({ action: 'auth_signup_complete', token: tok, sei: prof.sei, mei: prof.mei, dept: prof.dept, job: prof.job, password: pass }).then(function (r) { if (r.status !== 'success') throw { message: r.message }; gasSet(r); return r; }); },
    whoami: function () { var a = gasSaved(); return gasPost({ action: 'whoami', idToken: a ? a.token : '' }); },
    reset: function (email) { return gasPost({ action: 'auth_request_reset', email: email }).then(function (r) { if (r.status !== 'success') throw { message: r.message }; return r; }); },
    logout: function () { gasSet(null); return Promise.resolve(); },
    logoutAll: function () { var a = gasSaved(); return gasPost({ action: 'auth_logout_all', idToken: a ? a.token : '' }).then(function () { gasSet(null); }); },
    // account.html から（メールのリンク）
    verify: function (tok) { return gasPost({ action: 'auth_verify', token: tok }).then(function (r) { if (r.status !== 'success') throw { message: r.message }; gasSet(r); }); },
    setPassword: function (tok, pass) { return gasPost({ action: 'auth_reset_password', token: tok, password: pass }).then(function (r) { if (r.status !== 'success') throw { message: r.message }; gasSet(r); }); }
  };

  function load() {
    if (!enabled) return Promise.resolve(null);
    if (loading) return loading;
    if (MODE === 'gas') { loading = Promise.resolve(true); gasSet(gasSaved()); return loading; }
    loading = Promise.all([import(SDK + 'firebase-app.js'), import(SDK + 'firebase-auth.js'), fbApiKey()]).then(function (m) {
      if (!m[2]) throw new Error('アカウントの設定を受け取れませんでした');
      var app = m[0].initializeApp({ apiKey: m[2], authDomain: cfg.authDomain, projectId: cfg.projectId, appId: cfg.appId });
      fb = m[1]; auth = fb.getAuth(app); auth.languageCode = 'ja';
      fb.onAuthStateChanged(auth, function (u) {
        user = u ? { uid: u.uid, email: u.email || '', emailVerified: !!u.emailVerified, name: u.displayName || '' } : null;
        readyResolve(user); render();
        listeners.forEach(function (fn) { try { fn(user); } catch (e) { } });
      });
      return auth;
    }).catch(function (e) { readyResolve(null); console.warn('アカウント機能を読み込めませんでした', e); return null; });
    return loading;
  }

  // Firebase のウェブAPIキー（公開されてよい値）は GAS の auth_config から受け取り、端末に覚える（リポジトリに書かない）
  function fbApiKey() {
    if (cfg.apiKey) return Promise.resolve(cfg.apiKey);
    var c = null; try { c = localStorage.getItem('auth_cfg_v1'); } catch (e) { }
    if (c) return Promise.resolve(c);
    return gasPost({ action: 'auth_config' }).then(function (r) { var k = r && r.status === 'success' && /^[A-Za-z0-9_-]{20,60}$/.test(r.apiKey || '') ? r.apiKey : ''; if (k) { try { localStorage.setItem('auth_cfg_v1', k); } catch (e) { } } return k; }).catch(function () { return ''; });
  }

  function getToken() {
    if (!enabled) return Promise.resolve('');
    if (MODE === 'gas') { var a = gasSaved(); if (!a && user) gasSet(null); return Promise.resolve(a ? a.token : ''); }
    return load().then(function () { return ready; }).then(function () {
      return auth && auth.currentUser ? auth.currentUser.getIdToken() : '';
    }).catch(function () { return ''; });
  }

  // ---------- 画面 ----------
  var CSS = '' +
    '.au-back{position:fixed;inset:0;background:rgba(0,0,0,.35);z-index:120;display:none;align-items:flex-end;justify-content:center}' +
    '.au-back.on{display:flex}' +
    '.au-sheet{background:#fff;color:#1c1c1e;width:100%;max-width:440px;max-height:92vh;overflow:auto;border-radius:16px 16px 0 0;padding:14px 16px calc(16px + env(safe-area-inset-bottom));font-family:-apple-system,BlinkMacSystemFont,"Hiragino Sans",sans-serif;font-size:15px;line-height:1.45;box-sizing:border-box}' +
    '@media(min-width:700px){.au-back{align-items:center}.au-sheet{border-radius:16px}}' +
    '.au-sheet h3{font-size:1rem;margin:0 0 6px;display:flex;align-items:center}' +
    '.au-sheet h3 button{margin-left:auto;border:0;background:none;font-size:1.3rem;color:#6e6e73;padding:2px 6px}' +
    '.au-tabs{display:flex;gap:6px;margin:6px 0 10px}' +
    '.au-tabs button{flex:1;border:1px solid rgba(60,60,67,.2);background:#fff;border-radius:999px;padding:7px 8px;font-size:.82rem;color:#1c1c1e}' +
    '.au-tabs button.on{background:#2e7d5b;border-color:#2e7d5b;color:#fff}' +
    '.au-sheet label{display:block;font-size:.75rem;color:#6e6e73;margin:8px 0 3px}' +
    '.au-sheet select{width:100%;box-sizing:border-box;border:1px solid rgba(60,60,67,.2);border-radius:9px;padding:9px 10px;font:inherit;font-size:.95rem;background:#fafafa;color:#1c1c1e}' +
    '.au-sheet input{width:100%;box-sizing:border-box;border:1px solid rgba(60,60,67,.2);border-radius:9px;padding:9px 10px;font:inherit;font-size:.95rem;background:#fafafa}' +
    '.au-sheet .au-go{width:100%;margin-top:12px;border:0;border-radius:10px;padding:11px 16px;background:#2e7d5b;color:#fff;font-weight:600;font-size:.95rem}' +
    '.au-sheet .au-go:disabled{opacity:.5}' +
    '.au-sheet .au-sub{border:0;background:none;color:#2e7d5b;font-size:.8rem;text-decoration:underline;padding:6px 0}' +
    '.au-sheet .au-note{font-size:.75rem;color:#6e6e73;margin:6px 0}' +
    '.au-sheet .au-msg{font-size:.82rem;margin-top:8px}.au-msg.ok{color:#2e7d5b}.au-msg.ng{color:#d32f2f}' +
    '.au-btn{border:1px solid rgba(60,60,67,.25);background:#fff;border-radius:999px;padding:4px 10px;font-size:.78rem;color:#2e7d5b;max-width:14em;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;cursor:pointer}';
  var back = null, tab = 'login', reason = '';
  function css() { if (document.getElementById('au-css')) return; var st = document.createElement('style'); st.id = 'au-css'; st.textContent = CSS; document.head.appendChild(st); }
  function sheet() {
    if (back) return back;
    css(); back = document.createElement('div'); back.className = 'au-back';
    back.addEventListener('click', function (e) { if (e.target === back) close(); });
    document.body.appendChild(back); return back;
  }
  function close() { if (back) back.classList.remove('on'); }
  function setMsg(t, ok) { var m = back && back.querySelector('.au-msg'); if (m) { m.textContent = t; m.className = 'au-msg ' + (ok ? 'ok' : 'ng'); } }
  function busy(b) { var g = back && back.querySelector('.au-go'); if (g) g.disabled = b; }
  function val(id) { var el = back.querySelector('#' + id); return el ? el.value.trim() : ''; }

  function draw() {
    var b = sheet(), h = '';
    h += '<h3>👤 アカウント<button aria-label="閉じる" data-a="close">×</button></h3>';
    if (reason) h += '<p class="au-note">' + esc(reason) + '</p>';
    if (user) {
      h += '<p style="margin:6px 0"><b>' + esc(user.name || user.email) + '</b>' + (user.name ? '<br><small>' + esc(user.email) + '</small>' : '') + '</p>';
      if (MODE === 'gas') h += '<button class="au-sub" data-a="logoutAll">すべての端末からログアウト</button>';
      if (!user.emailVerified) h += '<p class="au-note" style="color:#b26a00">メールアドレスの確認がまだです。届いたメールのリンクを開いてから「確認済みにする」を押してください。</p><button class="au-sub" data-a="resend">確認メールをもう一度送る</button> <button class="au-sub" data-a="reload">確認済みにする</button>';
      h += '<button class="au-go" data-a="logout" style="background:#6e6e73">ログアウト</button>';
    } else {
      h += '<div class="au-tabs"><button data-t="login" class="' + (tab === 'login' ? 'on' : '') + '">ログイン</button><button data-t="signup" class="' + (tab === 'signup' ? 'on' : '') + '">新規登録</button></div>';
      if (tab === 'reset') {
        h += '<p class="au-note">登録したメールアドレスに、パスワードを作り直すリンクを送ります。</p><label>メールアドレス</label><input id="au-email" type="email" autocomplete="email">' +
          '<button class="au-go" data-a="reset">リンクを送る</button><button class="au-sub" data-t="login">ログインに戻る</button>';
      } else if (tab === 'signup' && MODE === 'gas' && flags && flags.accountMail) {
        h += '<p class="au-note">メールアドレスに登録用のリンクを送ります。リンクを開いて、氏名・所属・職種・パスワードを入れると登録が終わります。</p>' +
          '<label>メールアドレス</label><input id="au-email" type="email" autocomplete="email">' +
          '<button class="au-go" data-a="signupStart">登録用のメールを送る</button>';
      } else {
        if (tab === 'signup') h += MODE === 'gas' ? profileHtml('au') : '<label>ユーザー名（表示用・任意）</label><input id="au-name" type="text" maxlength="30" autocomplete="nickname">';
        h += '<label>メールアドレス</label><input id="au-email" type="email" autocomplete="email">' +
          '<label>パスワード' + (tab === 'signup' ? '（英字と数字を混ぜて8文字以上）' : '') + '</label><input id="au-pass" type="password" autocomplete="' + (tab === 'signup' ? 'new-password' : 'current-password') + '">' +
          '<button class="au-go" data-a="' + tab + '">' + (tab === 'signup' ? (MODE === 'gas' ? '登録する' : '登録する（確認メールが届きます）') : 'ログイン') + '</button>';
        if (tab === 'login') h += '<button class="au-sub" data-t="reset">パスワードを忘れたとき</button>';
        else h += '<p class="au-note">' + (MODE === 'gas' ? 'パスワードはそのまま保存せず、元に戻せない形（ハッシュ）にしてから管理者のスプレッドシートに保存します。他のサービスと同じパスワードは使わないでください。' : 'パスワードはこのアプリのシートには保存されません（Googleの認証サービスが管理します）。') + '登録すると、お気に入り・メモを他の端末と同期できます。振り返りで削除などをするには、管理者がこのメールアドレスに権限を付ける必要があります。</p>';
      }
    }
    h += '<div class="au-msg"></div>';
    b.innerHTML = '<div class="au-sheet" role="dialog" aria-label="アカウント">' + h + '</div>';
    bindProfile(b, 'au');
    b.querySelectorAll('[data-t]').forEach(function (x) { x.onclick = function () { tab = x.getAttribute('data-t'); draw(); }; });
    b.querySelectorAll('[data-a]').forEach(function (x) { x.onclick = function () { act(x.getAttribute('data-a')); }; });
  }

  function act(a) {
    if (a === 'close') return close();
    if (MODE === 'gas') return actGas(a);
    if (!auth) return setMsg('アカウント機能を読み込めませんでした。通信を確認してください', false);
    var email = back.querySelector('#au-email') ? val('au-email') : '', pass = back.querySelector('#au-pass') ? back.querySelector('#au-pass').value : '';
    busy(true);
    var p;
    if (a === 'login') p = fb.signInWithEmailAndPassword(auth, email, pass).then(function () { close(); });
    else if (a === 'signup') {
      if (pass.length < 8 || !/[A-Za-z]/.test(pass) || !/[0-9]/.test(pass)) { busy(false); return setMsg('パスワードは英字と数字を混ぜて8文字以上にしてください', false); }
      var name = val('au-name');
      p = fb.createUserWithEmailAndPassword(auth, email, pass).then(function (c) {
        return (name ? fb.updateProfile(c.user, { displayName: name }) : Promise.resolve()).then(function () { return fb.sendEmailVerification(c.user); });
      }).then(function () { user = user && Object.assign(user, { name: name || user.name }); draw(); setMsg('登録しました。確認メールを送ったので、リンクを開いてください', true); });
    }
    else if (a === 'reset') p = fb.sendPasswordResetEmail(auth, email).then(function () { setMsg('登録があれば、パスワードを作り直すメールを送りました', true); });
    else if (a === 'resend') p = fb.sendEmailVerification(auth.currentUser).then(function () { setMsg('確認メールを送りました', true); });
    else if (a === 'reload') p = auth.currentUser.reload().then(function () { return auth.currentUser.getIdToken(true); }).then(function () {
      user.emailVerified = !!auth.currentUser.emailVerified; render(); draw();
      listeners.forEach(function (fn) { try { fn(user); } catch (e) { } });
      setMsg(user.emailVerified ? '確認できました' : 'まだ確認されていません。メールのリンクを開いてください', user.emailVerified);
    });
    else if (a === 'logout') p = fb.signOut(auth).then(function () { close(); });
    if (p) p.catch(function (e) { setMsg(msgOf(e), false); }).then(function () { busy(false); });
  }

  function actGas(a) {
    var email = back.querySelector('#au-email') ? val('au-email') : '', pass = back.querySelector('#au-pass') ? back.querySelector('#au-pass').value : '';
    var p;
    if (a === 'login') { if (!email || !pass) return setMsg('メールアドレスとパスワードを入れてください', false); p = gasApi.login(email, pass).then(function () { close(); }); }
    else if (a === 'signup') {
      var prof = readProfile(back, 'au'); if (prof.error) return setMsg(prof.error, false);
      if (!email) return setMsg('メールアドレスを入れてください', false);
      if (pwBad(pass)) return setMsg('パスワードは英字と数字を混ぜて8文字以上にしてください', false);
      p = gasApi.signup(email, pass, prof).then(function (r) { setMsg((r && r.message) || '登録を受け付けました', true); });
    }
    else if (a === 'signupStart') { if (!email) return setMsg('メールアドレスを入れてください', false); p = gasApi.signupStart(email).then(function (r) { setMsg((r && r.message) || 'メールを送りました', true); }); }
    else if (a === 'reset') { if (!email) return setMsg('メールアドレスを入れてください', false); p = gasApi.reset(email).then(function () { setMsg('登録があれば、パスワードを作り直すメールを送りました（30分有効）', true); }); }
    else if (a === 'logout') p = gasApi.logout().then(function () { close(); });
    else if (a === 'logoutAll') { if (!confirm('この端末も含め、すべての端末でログアウトします。よろしいですか？')) return; p = gasApi.logoutAll().then(function () { close(); }); }
    if (!p) return;
    busy(true); setMsg('処理中…', true);
    p.catch(function (e) { setMsg((e && e.message) || '通信できませんでした。電波を確認してください', false); }).then(function () { busy(false); });
  }

  function open(why) {
    if (!enabled) { alert('アカウント機能はまだ準備中です'); return; }
    reason = why || ''; tab = 'login'; sheet();
    Promise.all([load().then(function () { return ready; }), gasFlags()]).then(function () { draw(); back.classList.add('on'); });
  }

  function label() { return user ? '👤 ' + (user.name || user.email.split('@')[0]) + (user.emailVerified ? '' : '（未確認）') : '👤 ログイン'; }
  function render() { mounts.forEach(function (el) { el.innerHTML = '<button type="button" class="au-btn">' + esc(label()) + '</button>'; el.firstChild.onclick = function () { open(''); }; }); }
  function mount(el) {
    if (!el || !enabled) return;
    css(); mounts.push(el); render(); load();
  }
  function onChange(fn) { listeners.push(fn); if (enabled) load(); }

  function openTab(t, why) { open(why); tab = t; Promise.all([ready, gasFlags()]).then(function () { draw(); }); }
  window.Auth = { enabled: enabled, mode: MODE, gas: gasApi, ready: ready, load: load, getToken: getToken, onChange: onChange, open: open, openTab: openTab, mount: mount, flags: gasFlags, profileHtml: profileHtml, bindProfile: bindProfile, readProfile: readProfile, get user() { return user; } };
})();
