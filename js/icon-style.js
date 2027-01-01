// ホーム画面に追加するときのアイコンを、5種類から選べるようにする（端末ごとに localStorage icon_style_v1）。
// ページの <link rel="manifest" href="manifest-(pocket|review|home)…"> からどのツールかを見て、
// apple-touch-icon・icon・manifest と、[data-icon-tool] の画像を選んだ絵に差し替える。<head> の link の後で読み込む。
// iPhone は追加したときのアイコンを覚えるので、選び直したら、ホーム画面のアイコンを消して追加し直す。
(function () {
  var STYLES = [
    { id: 'bear', name: 'くまさん' }, { id: 'navy', name: 'ネイビー' }, { id: 'bunny', name: 'うさぎ' },
    { id: 'glass', name: 'ガラス' }, { id: 'penguin', name: 'ペンギン' }];
  var K = 'icon_style_v1', st = 'bear';
  try { st = localStorage.getItem(K) || 'bear'; } catch (e) { }
  if (!STYLES.some(function (s) { return s.id === st; })) st = 'bear';
  function tool() {
    var m = document.querySelector('link[rel="manifest"]'); var h = m ? m.getAttribute('href') || '' : '';
    var r = h.match(/manifest-(pocket|review|home)/); return r ? r[1] : 'home';
  }
  var T = tool();
  function src(t, n, s) { return 'icons/' + (s || st) + '-' + t + '-' + n + '.png'; }
  function setHref(sel, v) { var el = document.querySelector(sel); if (el) el.setAttribute('href', v); }
  function apply() {
    setHref('link[rel="apple-touch-icon"]', src(T, 180));
    setHref('link[rel="icon"]', src(T, 192));
    setHref('link[rel="manifest"]', 'manifest-' + T + (st === 'bear' ? '' : '-' + st) + '.webmanifest');
    if (document.body) document.querySelectorAll('img[data-icon-tool]').forEach(function (img) { img.src = src(img.getAttribute('data-icon-tool'), 180); });
  }
  apply();
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', apply);
  window.IconStyle = {
    styles: STYLES, tool: T, src: src,
    get: function () { return st; },
    set: function (s) { if (!STYLES.some(function (x) { return x.id === s; })) return; st = s; try { localStorage.setItem(K, s); } catch (e) { } apply(); }
  };
})();
