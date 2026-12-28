// 小児振り返りの各画面（ポータル・ブリーフィング・デブリーフィング・事案検索・ダッシュボード）で読み込む。
// 1) GAS への通信に、ログイン中ならトークン（idToken）を付ける
// 2) サーバーが「振り返りはログイン必須」（スクリプト プロパティ REVIEW_LOGIN=1）なら、
//    ログインしていない人にはログイン・新規登録、メンバー未満の人には権限の案内を、画面の入口で出す
// 本当の鍵はGAS側（メンバー未満には事案を返さない）。この画面の案内は使いやすさのため。
// js/auth-config.js → js/auth.js の後に読み込む。
(function () {
  if (!window.Auth || !Auth.enabled) return;
  var GAS = /^https:\/\/script\.google\.com\/macros\/s\//;
  var orig = window.fetch.bind(window);
  window.fetch = function (url, opt) {
    try {
      if (typeof url === 'string' && GAS.test(url) && opt && String(opt.method || '').toUpperCase() === 'POST' && typeof opt.body === 'string' && opt.body.charAt(0) === '{') {
        return Auth.getToken().then(function (t) {
          if (t) { var b = JSON.parse(opt.body); if (!b.idToken) { b.idToken = t; opt = Object.assign({}, opt, { body: JSON.stringify(b) }); } }
          return orig(url, opt);
        });
      }
    } catch (e) { }
    return orig(url, opt);
  };

  // 印刷用に iframe の中で開かれたときは、案内を出さない（トークンは上で付く）
  if (window.top !== window) return;
  var RANKS = ['一般', 'メンバー', '管理者', '上位管理者'];
  var box = null, shown = false;
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function hideLoaders() { ['global-loader', 'loader'].forEach(function (id) { var el = document.getElementById(id); if (el) el.style.display = 'none'; }); }
  function show(kind, info) {
    hideLoaders();
    if (!box) {
      box = document.createElement('div');
      box.id = 'review-gate';
      box.style.cssText = 'position:fixed;inset:0;z-index:115;background:#f2f2f7;display:flex;align-items:center;justify-content:center;padding:calc(20px + env(safe-area-inset-top)) 16px 20px;font-family:-apple-system,BlinkMacSystemFont,"Hiragino Sans",sans-serif;color:#1c1c1e';
      document.body.appendChild(box);
    }
    var btn = 'display:block;width:100%;margin-top:10px;border:0;border-radius:10px;padding:12px;font-size:1rem;font-weight:600;';
    var h = '<div style="max-width:420px;width:100%;background:#fff;border-radius:16px;padding:20px;line-height:1.55">' +
      '<div style="font-size:1.1rem;font-weight:800;margin-bottom:8px">🔒 小児振り返り</div>';
    if (kind === 'login') {
      h += '<p style="font-size:.92rem">ブリーフィング・デブリーフィングなどの振り返りは、ログインした人だけが使えます。はじめての人は「新規登録」からアカウントを作ってください。</p>' +
        '<button data-g="login" style="' + btn + 'background:#2e7d5b;color:#fff">ログイン</button>' +
        '<button data-g="signup" style="' + btn + 'background:#fff;color:#2e7d5b;border:1px solid #2e7d5b">新規登録</button>';
    } else {
      h += '<p style="font-size:.92rem">' + esc(info && info.email || '') + ' でログインしています。</p>' +
        '<p style="font-size:.92rem">小児振り返りは「メンバー」以上の権限で使えます。今の権限は「' + esc(info && info.role || '一般') + '」です。上位管理者に、権限を「メンバー」にしてもらってください。</p>' +
        '<button data-g="account" style="' + btn + 'background:#fff;color:#2e7d5b;border:1px solid #2e7d5b">アカウントを切り替える</button>';
    }
    h += '<a href="index.html" style="' + btn + 'text-align:center;text-decoration:none;background:#e5e5ea;color:#1c1c1e;box-sizing:border-box">🏠 トップに戻る</a></div>';
    box.innerHTML = h; box.style.display = 'flex'; shown = true;
    box.querySelectorAll('[data-g]').forEach(function (b) {
      b.onclick = function () { var g = b.getAttribute('data-g'); if (g === 'signup') Auth.openTab('signup', ''); else Auth.open(''); };
    });
  }
  function hide() {
    if (box) box.style.display = 'none';
    // 案内を出していた（データを読めなかった）なら、ログイン後に読み直す
    if (shown) { shown = false; location.reload(); }
  }
  var seq = 0;
  function check() {
    var my = ++seq;
    Auth.flags().then(function (f) {
      if (my !== seq) return;
      if (!f || !f.reviewLogin) return hide();
      return Auth.ready.then(function (u) {
        if (my !== seq) return;
        if (!u) return show('login');
        return Auth.gas.whoami().then(function (r) {
          if (my !== seq) return;
          if (!r || !r.loggedIn) return show('login');
          if (RANKS.indexOf(r.role || '一般') < 1) return show('member', r);
          hide();
        });
      });
    }).catch(function () { });
  }
  Auth.load(); check();
  Auth.onChange(function () { check(); });
})();
