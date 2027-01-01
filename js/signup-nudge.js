// ログインしていない人に、アカウント登録をやさしく案内する（使うのは止めない）。
// <div id="signup-nudge"></div> のある画面で、js/auth.js の後に読み込む。「あとで」で14日間出さない。
(function () {
  var box = document.getElementById('signup-nudge');
  if (!box || !window.Auth || !Auth.enabled) return;
  var K = 'signup_nudge_until';
  function later() { try { return Number(localStorage.getItem(K) || 0) > Date.now(); } catch (e) { return false; } }
  function hide() { box.style.display = 'none'; box.innerHTML = ''; }
  function show() {
    box.innerHTML = '<div style="display:flex;gap:10px;align-items:flex-start;background:#eef6f1;border:1px solid rgba(46,125,91,.25);border-radius:14px;padding:12px 14px;margin:0 0 12px;font-size:.85rem;line-height:1.5;color:#1c1c1e">' +
      '<span style="font-size:1.2rem">👤</span><div style="flex:1"><b>アカウントを登録しませんか</b><br>お気に入り・メモを他の端末と同期できて、機種変更しても消えません。登録しなくても、今までどおり使えます。' +
      '<div style="display:flex;gap:8px;margin-top:8px"><button type="button" data-n="go" style="border:0;border-radius:999px;padding:7px 14px;background:#2e7d5b;color:#fff;font-weight:600;font-size:.82rem">登録する</button>' +
      '<button type="button" data-n="later" style="border:1px solid rgba(60,60,67,.2);border-radius:999px;padding:7px 14px;background:#fff;color:#6e6e73;font-size:.82rem">あとで</button></div></div></div>';
    box.style.display = '';
    box.querySelector('[data-n=go]').onclick = function () { Auth.openTab('signup', ''); };
    box.querySelector('[data-n=later]').onclick = function () { try { localStorage.setItem(K, String(Date.now() + 14 * 86400000)); } catch (e) { } hide(); };
  }
  function check(u) { if (u || later()) hide(); else show(); }
  hide(); Auth.load(); Auth.ready.then(check); Auth.onChange(check);
})();
