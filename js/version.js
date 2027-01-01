// アプリ（画面・JS）の版数。画面やJSを変えたら1つ上げ、pocket-sw.js の VERSION も 'pocket-' + 同じ値にする
// （tests/run.js がそろっているか確かめる）。版数は class="app-version" の場所に表示する。
(function (g) {
  var V = 'v24';
  g.APP_VERSION = V;
  function fill() { var a = document.querySelectorAll('.app-version'); for (var i = 0; i < a.length; i++) a[i].textContent = V; }
  if (typeof document !== 'undefined') { if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', fill); else fill(); }
})(typeof window !== 'undefined' ? window : globalThis);
