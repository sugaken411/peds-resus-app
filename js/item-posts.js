// 項目（薬剤・物品・セット）ごとの意見・根拠の投稿（ポケット支援ツール）。
// 送信先は GAS の doPost action "item_post"（「マスタへの意見」シート）。ログインした人だけ送れる。
// 管理者が master.html で公開・採用にしたものだけ内容を表示し、確認中は件数だけ出す。投稿者は表示しない。
// 見た目は js/feedback.js の fb-* を使う（feedback.js を先に読み込む）。
(function () {
  var KINDS = [['根拠・文献', '📚 根拠・文献'], ['ガイドライン', '📘 ガイドライン'], ['意見', '💬 意見'], ['誤りの指摘', '⚠️ 誤りの指摘'], ['質問', '❓ 質問']];
  var api = '', cur = null, kind = '', box = null;
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function safeUrl(u) { return /^https:\/\/[^\s"'<>]+$/.test(String(u || '')) ? u : ''; }
  // 項目の詳細に出すHTML。t: 表ID（S/C/E/SET/A）、name: 表示名、pending: 確認待ちの変更があるか
  function html(posts, t, name, pending) {
    var p = posts || { open: 0, items: [] }, h = '';
    (p.items || []).forEach(function (x) {
      var u = safeUrl(x.url);
      h += '<div class="ip-item"><b>' + esc(x.kind) + '</b>' + (x.status === '採用' ? ' <span class="badge chg">採用</span>' : '') + ' <span class="ip-d">' + esc(x.date) + '</span><br>' + esc(x.text).replace(/\n/g, '<br>') +
        (u ? '<br><a href="' + esc(u) + '" target="_blank" rel="noopener noreferrer" onclick="event.stopPropagation()">出典を開く ↗</a>' : '') + (x.memo ? '<br><span class="ip-d">管理者: ' + esc(x.memo) + '</span>' : '') + '</div>';
    });
    var lead = pending ? '📣 この変更について、意見や根拠（文献・ガイドライン）を募集しています。' : '';
    return '<div class="ipbox">' + (lead ? '<div>' + lead + '</div>' : '') + h +
      (p.open ? '<div class="ip-d">管理者が確認中の投稿 ' + p.open + '件</div>' : '') +
      '<button type="button" class="fb-item" data-ip-t="' + esc(t) + '" data-ip-n="' + esc(name) + '" onclick="event.stopPropagation();ItemPosts.open(this.dataset.ipT,this.dataset.ipN)">💬 意見・根拠を送る</button></div>';
  }
  var CSS = '.ipbox{grid-column:1/-1;font-size:.74rem;color:#3a3a3c;margin-top:4px}.item:not(.open) .ipbox{display:none}' +
    '.ip-item{background:#f6f6f8;border-radius:6px;padding:4px 7px;margin:4px 0}.ip-d{color:#6e6e73;font-size:.7rem}';
  function css() { if (document.getElementById('ip-css')) return; var s = document.createElement('style'); s.id = 'ip-css'; s.textContent = CSS; document.head.appendChild(s); }
  function build() {
    if (box) return;
    box = document.createElement('div'); box.className = 'fb-back'; box.id = 'ip-back';
    box.innerHTML = '<div class="fb-sheet" role="dialog" aria-modal="true" aria-labelledby="ip-h"><h3 id="ip-h">💬 意見・根拠を送る<button type="button" aria-label="閉じる" onclick="ItemPosts.close()">×</button></h3>' +
      '<div class="fb-ctx" id="ip-target"></div>' +
      '<div class="fb-warn">患者さんの情報（名前・ID・年齢と日付の組み合わせなど）や、個人を責める内容は書かないでください。送った内容は管理者が確かめてから、ポケットに公開されることがあります（送った人の名前は出ません）。</div>' +
      '<div class="fb-types" id="ip-kinds">' + KINDS.map(function (k) { return '<button type="button" data-k="' + k[0] + '">' + k[1] + '</button>'; }).join('') + '</div>' +
      '<label class="fb-l" for="ip-text">内容（1000字まで）</label><textarea id="ip-text" maxlength="1000" placeholder="例: 添付文書2026年改訂で小児の上限が○mgに変わっています"></textarea>' +
      '<label class="fb-l" for="ip-url">出典のURL（あれば。https:// で始まるもの）</label><input type="text" id="ip-url" inputmode="url" maxlength="500" placeholder="https://">' +
      '<div class="fb-row"><button type="button" class="fb-send" id="ip-send">送る</button><span class="fb-msg" id="ip-msg"></span></div></div>';
    document.body.appendChild(box);
    box.addEventListener('click', function (e) { if (e.target === box) close(); });
    box.querySelectorAll('#ip-kinds button').forEach(function (b) { b.onclick = function () { kind = b.dataset.k; box.querySelectorAll('#ip-kinds button').forEach(function (x) { x.classList.toggle('on', x === b); }); }; });
    document.getElementById('ip-send').onclick = send;
  }
  function msg(t, ok) { var m = document.getElementById('ip-msg'); m.textContent = t; m.className = 'fb-msg ' + (ok ? 'ok' : 'ng'); }
  function open(t, name) {
    if (!window.Auth || !Auth.enabled) { alert('今はアカウントの仕組みが使えないため、送れません。'); return; }
    if (!Auth.user) { Auth.open('意見・根拠を送るにはログインしてください（登録していない人は新規登録）'); return; }
    css(); build(); cur = { t: t, name: name }; kind = '';
    box.querySelectorAll('#ip-kinds button').forEach(function (x) { x.classList.remove('on'); });
    document.getElementById('ip-target').textContent = '対象: ' + name;
    document.getElementById('ip-text').value = ''; document.getElementById('ip-url').value = ''; msg('', true);
    document.getElementById('ip-send').disabled = false;
    box.classList.add('on'); document.getElementById('ip-text').focus();
  }
  function close() { if (box) box.classList.remove('on'); }
  async function send() {
    var text = document.getElementById('ip-text').value.trim(), url = document.getElementById('ip-url').value.trim();
    if (!kind) return msg('種類を選んでください');
    if (!text) return msg('内容を書いてください');
    if (url && !safeUrl(url)) return msg('URLは https:// で始まるものを入れてください');
    var b = document.getElementById('ip-send'); b.disabled = true; msg('送っています…', true);
    var r;
    try {
      var tok = await Auth.getToken();
      var res = await fetch(api, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'item_post', idToken: tok, t: cur.t, name: cur.name, kind: kind, text: text, url: url }) });
      r = await res.json();
    } catch (e) { r = { status: 'error', message: '通信できませんでした。電波を確認してもう一度送ってください' }; }
    if (r.status === 'success') { msg('送りました。管理者が確かめます。ありがとうございました', true); setTimeout(close, 1800); }
    else { b.disabled = false; if (r.code === 'login_required' && window.Auth) { close(); Auth.open('もう一度ログインしてください'); } else msg(r.message || '送れませんでした'); }
  }
  window.ItemPosts = { init: function (o) { api = o.api; }, html: html, open: open, close: close };
})();
