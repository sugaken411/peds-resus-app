// ポケット支援ツールだけを配るときの入口（pocket.html?solo=1）。
// 一度このURLで開いた端末では、ポケット支援ツールとスコア画面に、トップ（救急ツールのホーム）・小児振り返りへのリンクを出さない。
// ログイン中の「メンバー」以上の人にだけ「🏠 ホーム」を出す。リンクを隠すだけで鍵ではない（鍵は振り返りのログイン必須）。
// ホームから開いたとき（?solo=0）は元に戻る。<head> で読み込む（リンクが一瞬見えないように）。
(function () {
  var K = 'pocket_solo_v1', q = new URLSearchParams(location.search);
  try { if (q.get('solo') === '1') localStorage.setItem(K, '1'); else if (q.get('solo') === '0') localStorage.removeItem(K); } catch (e) { }
  var solo = false; try { solo = localStorage.getItem(K) === '1'; } catch (e) { }
  window.POCKET_SOLO = solo;
  if (!solo) return;
  var HIDE = '[data-home]{display:none!important}';
  var st = document.createElement('style'); st.textContent = HIDE; document.head.appendChild(st);
  var RANKS = ['一般', 'メンバー', '管理者', '上位管理者'];
  function role() {
    if (window.Auth && Auth.enabled) { var u = Auth.user; return u ? (u.role || '一般') : ''; }
    try { var a = JSON.parse(localStorage.getItem('pocket_auth_v1') || 'null'); return a && a.token && a.exp > Date.now() ? (a.role || '一般') : ''; } catch (e) { return ''; }
  }
  function apply() {
    var ok = RANKS.indexOf(role()) >= 1;
    st.textContent = ok ? '' : HIDE;
    document.querySelectorAll('[data-home]').forEach(function (a) {
      if (a.dataset.disp === undefined) a.dataset.disp = a.style.display || '';
      if (ok) { a.style.display = a.dataset.disp; if (a.hasAttribute('data-home-label')) a.textContent = a.getAttribute('data-home-label'); }
      else a.style.setProperty('display', 'none', 'important');
    });
  }
  function hook() { apply(); if (window.Auth && Auth.enabled) { Auth.onChange(apply); Auth.ready.then(apply); } }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', hook); else hook();
})();
