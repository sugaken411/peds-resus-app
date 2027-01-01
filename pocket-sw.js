// ポケット支援ツールのオフライン用 Service Worker。
// 画面とJSを端末に保存し、通信できないとき・電波が弱くて遅いときは保存分で開く（マスタは pocket.html が localStorage に保存）。
// 画面やJSを更新したら VERSION を上げ、js/version.js の版数も同じにする（tests/run.js が確かめる）。
const VERSION = 'pocket-v25';
const FILES = ['index.html', 'pocket.html', 'js/auth-config.js', 'js/auth.js', 'account.html', 'scores.html', 'js/drugcalc.js', 'js/master-guard.js', 'js/item-posts.js', 'js/version.js', 'js/scores-index.js', 'js/feedback.js', 'js/solo.js', 'js/icon-style.js', 'js/signup-nudge.js', 'icons.html', 'manifest-pocket.webmanifest', 'icons/pocket-180.png', 'icons/pocket-192.png'];
// 保存分がある画面は、通信がこの時間内に終わらなければ保存分を先に出す（通信は続けて、届いたら次回用に保存）
const WAIT_MS = 3000;
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('pocket-') && k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// 同じサイトの画面・JSだけ扱う（GASやDriveなど外部は素通し）。通信優先、遅い・失敗したら保存分
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  // 端末のHTTPキャッシュを使わず毎回サーバーに確かめる（古い画面が残らないように）
  let saving = null;
  const net = fetch(new Request(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })).then(res => {
    if (res.ok) { const cp = res.clone(); saving = caches.open(VERSION).then(c => c.put(e.request, cp)); }
    return res;
  });
  e.waitUntil(net.then(() => saving).catch(() => {}));
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then(hit => {
    if (!hit) return net; // 保存分がなければ通信を待つ
    let timer;
    const slow = new Promise(r => { timer = setTimeout(() => r(hit), WAIT_MS); });
    return Promise.race([net.then(res => { clearTimeout(timer); return res.ok ? res : hit; }, () => { clearTimeout(timer); return hit; }), slow]);
  }));
});
