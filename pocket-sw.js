// ポケット支援ツールのオフライン用 Service Worker。
// 画面とJSを端末に保存し、通信できないときは保存分で開く（マスタは pocket.html が localStorage に保存）。
// 画面やJSを更新したら VERSION を上げる。
const VERSION = 'pocket-v20';
const FILES = ['index.html', 'pocket.html', 'js/auth-config.js', 'js/auth.js', 'account.html', 'scores.html', 'js/drugcalc.js', 'js/scores-index.js', 'js/feedback.js', 'js/solo.js', 'js/icon-style.js', 'js/signup-nudge.js', 'icons.html', 'manifest-pocket.webmanifest', 'icons/pocket-180.png', 'icons/pocket-192.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('pocket-') && k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// 同じサイトの画面・JSだけ扱う（GASやDriveなど外部は素通し）。通信優先、失敗したら保存分
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  // 端末のHTTPキャッシュを使わず毎回サーバーに確かめる（古い画面が残らないように）
  e.respondWith(fetch(new Request(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })).then(res => {
    if (res.ok) { const cp = res.clone(); caches.open(VERSION).then(c => c.put(e.request, cp)); }
    return res;
  }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
