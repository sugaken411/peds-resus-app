// 使った人からのエラー・質問・要望・感想の投稿フォーム（ポケット支援ツール・スコアツール共通）。
// 送信先は GAS の doPost action "submit_feedback"（スプレッドシート「フィードバック」シートに1行追加）。
// 使い方: このファイルを script タグで読み込み、Feedback.init({ api, page, ctx }) を呼ぶ。
//   ctx() は { tab, mode, weight } を返す関数（今どのタブか等。無ければ省略可）。
//   Feedback.open({ target }) で、項目名を入れた状態で開く。Feedback.button(label, target) はボタンのHTML。
(function () {
  var APP_VERSION = 'pocket-v7';
  var TYPES = [
    ['エラー', '🐞 エラー・おかしな表示'],
    ['質問', '❓ 質問'],
    ['要望', '💡 要望・追加してほしい'],
    ['感想', '💬 感想']
  ];
  var MAX_TEXT = 1000;
  var LIMIT_KEY = 'pocket_fb_sent_v1';
  var DRAFT_KEY = 'pocket_fb_draft_v1';
  var CID_KEY = 'pocket_fb_cid_v1';
  var cfg = { api: '', page: 'pocket', ctx: null };
  var target = '';

  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function ls(k, v) { try { if (v === undefined) return localStorage.getItem(k); if (v === null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) { return null; } }
  function cid() { var c = ls(CID_KEY); if (!c) { c = Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4); ls(CID_KEY, c); } return c; }
  function sentTimes() { try { var a = JSON.parse(ls(LIMIT_KEY) || '[]'); return Array.isArray(a) ? a.filter(function (t) { return Date.now() - t < 864e5; }) : []; } catch (e) { return []; } }
  // 端末側の連投制限: 30秒に1件、1日10件まで（サーバー側でも制限する）
  function limitMsg() {
    var a = sentTimes();
    if (a.length && Date.now() - a[a.length - 1] < 30000) return '続けて送るときは30秒ほどあけてください。';
    if (a.length >= 10) return 'この端末から今日送れる件数（10件）に達しました。明日またお願いします。';
    return '';
  }

  var CSS = '' +
    '.fb-back{position:fixed;inset:0;background:rgba(0,0,0,.35);z-index:100;display:none;align-items:flex-end;justify-content:center}' +
    '.fb-back.on{display:flex}' +
    '.fb-sheet{background:#fff;color:#1c1c1e;width:100%;max-width:560px;max-height:92vh;overflow:auto;border-radius:16px 16px 0 0;padding:14px 16px calc(16px + env(safe-area-inset-bottom));font-family:-apple-system,BlinkMacSystemFont,"Hiragino Sans",sans-serif;font-size:15px;line-height:1.45;box-sizing:border-box}' +
    '@media(min-width:700px){.fb-back{align-items:center}.fb-sheet{border-radius:16px}}' +
    '.fb-sheet h3{font-size:1rem;margin:0 0 4px;display:flex;align-items:center}' +
    '.fb-sheet h3 button{margin-left:auto;border:0;background:none;font-size:1.3rem;color:#6e6e73;padding:2px 6px}' +
    '.fb-sheet .fb-note{font-size:.75rem;color:#6e6e73;margin:4px 0}' +
    '.fb-sheet .fb-warn{font-size:.78rem;color:#b26a00;background:#fff4e0;border-radius:8px;padding:6px 8px;margin:8px 0}' +
    '.fb-types{display:flex;flex-wrap:wrap;gap:6px;margin:8px 0}' +
    '.fb-types button{border:1px solid rgba(60,60,67,.2);background:#fff;border-radius:999px;padding:6px 11px;font-size:.82rem;color:#1c1c1e}' +
    '.fb-types button.on{background:var(--accent,#2e7d5b);border-color:var(--accent,#2e7d5b);color:#fff}' +
    '.fb-sheet label.fb-l{display:block;font-size:.75rem;color:#6e6e73;margin:8px 0 3px}' +
    '.fb-sheet input[type=text],.fb-sheet textarea{width:100%;box-sizing:border-box;border:1px solid rgba(60,60,67,.2);border-radius:9px;padding:8px 10px;font:inherit;font-size:.9rem;background:#fafafa}' +
    '.fb-sheet textarea{min-height:7em;resize:vertical}' +
    '.fb-sheet .fb-ctx{font-size:.75rem;color:#3a3a3c;background:#f6f6f8;border-radius:8px;padding:6px 8px;margin-top:8px}' +
    '.fb-sheet .fb-row{display:flex;gap:8px;align-items:center;margin-top:10px}' +
    '.fb-sheet .fb-send{border:0;border-radius:10px;padding:10px 16px;background:var(--accent,#2e7d5b);color:#fff;font-weight:600;font-size:.95rem}' +
    '.fb-sheet .fb-send:disabled{opacity:.5}' +
    '.fb-sheet .fb-msg{font-size:.82rem}' +
    '.fb-sheet .fb-msg.ok{color:#2e7d5b}.fb-sheet .fb-msg.ng{color:#d32f2f}' +
    '.fb-hp{position:absolute;left:-9999px;width:1px;height:1px;overflow:hidden}' +
    '.fb-open{border:1px solid rgba(60,60,67,.2);background:#fff;border-radius:999px;padding:6px 11px;font-size:.8rem;color:var(--accent,#2e7d5b)}' +
    '.fb-item{display:inline-block;margin-top:6px;border:0;background:none;padding:2px 0;font-size:.75rem;color:var(--accent,#2e7d5b);text-decoration:underline}';

  // ボタンはフォームを開く前から出るので、見た目のCSSは読み込んだ時点で入れる
  function injectCss() {
    if (document.getElementById('fb-css') || !document.head) return;
    var st = document.createElement('style'); st.id = 'fb-css'; st.textContent = CSS; document.head.appendChild(st);
  }
  injectCss();

  function build() {
    if (document.getElementById('fb-back')) return;
    injectCss();
    var d = document.createElement('div'); d.className = 'fb-back'; d.id = 'fb-back';
    d.innerHTML = '<div class="fb-sheet" role="dialog" aria-modal="true" aria-labelledby="fb-title">' +
      '<h3 id="fb-title">💬 エラー・質問・要望を送る<button type="button" aria-label="閉じる" data-fb="close">×</button></h3>' +
      '<p class="fb-note">開発・管理をしている担当者に届きます。個別の返信はしていません。</p>' +
      '<div class="fb-warn">⚠️ 患者さんの名前・ID・生年月日など、個人が分かる情報は書かないでください。急ぎの判断は上級医・薬剤師に確認してください。</div>' +
      '<div class="fb-types" id="fb-types">' + TYPES.map(function (t, i) { return '<button type="button" data-v="' + esc(t[0]) + '"' + (i === 0 ? ' class="on"' : '') + '>' + esc(t[1]) + '</button>'; }).join('') + '</div>' +
      '<label class="fb-l" for="fb-target">どの項目について（任意）</label>' +
      '<input type="text" id="fb-target" maxlength="100" placeholder="例: ボスミン、気管チューブ、JCS">' +
      '<label class="fb-l" for="fb-text">内容（' + MAX_TEXT + '字まで）</label>' +
      '<textarea id="fb-text" maxlength="' + MAX_TEXT + '" placeholder="例: 13kgで入れると上限の表示が2つ出る／◯◯の薬剤を追加してほしい"></textarea>' +
      '<div class="fb-note" id="fb-count">0 / ' + MAX_TEXT + '</div>' +
      '<label class="fb-hp" aria-hidden="true">この欄は空のまま<input type="text" id="fb-hp" tabindex="-1" autocomplete="off"></label>' +
      '<label class="fb-note" id="fb-w-wrap" style="display:none;margin-top:6px"><input type="checkbox" id="fb-w"> 計算に使った体重も一緒に送る（<span id="fb-w-val"></span>。計算の確認用）</label>' +
      '<div class="fb-ctx" id="fb-ctx"></div>' +
      '<div class="fb-row"><button type="button" class="fb-send" id="fb-send" data-fb="send">送信</button><span class="fb-msg" id="fb-msg" aria-live="polite"></span></div>' +
      '</div>';
    document.body.appendChild(d);
    d.addEventListener('click', function (ev) {
      if (ev.target === d) return close();
      var b = ev.target.closest ? ev.target.closest('button') : null; if (!b) return;
      if (b.dataset.fb === 'close') return close();
      if (b.dataset.fb === 'send') return send();
      if (b.parentNode && b.parentNode.id === 'fb-types') {
        Array.prototype.forEach.call(b.parentNode.children, function (x) { x.classList.toggle('on', x === b); });
      }
    });
    var ta = d.querySelector('#fb-text');
    ta.addEventListener('input', function () { d.querySelector('#fb-count').textContent = ta.value.length + ' / ' + MAX_TEXT; ls(DRAFT_KEY, ta.value || null); });
    document.addEventListener('keydown', function (ev) { if (ev.key === 'Escape' && d.classList.contains('on')) close(); });
  }

  function ctxNow() { var c = {}; try { c = (cfg.ctx && cfg.ctx()) || {}; } catch (e) { c = {}; } return c; }
  function ctxText(c) { return ['ページ: ' + (cfg.pageLabel || cfg.page), c.tab ? 'タブ: ' + c.tab : '', c.mode ? 'モード: ' + c.mode : ''].filter(String).join(' ・ '); }

  function open(opt) {
    build();
    opt = opt || {};
    target = opt.target || '';
    var d = document.getElementById('fb-back');
    d.querySelector('#fb-target').value = target;
    var ta = d.querySelector('#fb-text');
    if (!ta.value) ta.value = ls(DRAFT_KEY) || '';
    d.querySelector('#fb-count').textContent = ta.value.length + ' / ' + MAX_TEXT;
    var c = ctxNow();
    d.querySelector('#fb-ctx').textContent = '一緒に送る情報: ' + ctxText(c) + ' ・ 送信日時';
    var ww = d.querySelector('#fb-w-wrap');
    if (c.weight) { ww.style.display = 'block'; d.querySelector('#fb-w-val').textContent = c.weight; d.querySelector('#fb-w').checked = false; } else ww.style.display = 'none';
    var m = d.querySelector('#fb-msg'); m.textContent = ''; m.className = 'fb-msg';
    d.querySelector('#fb-send').disabled = false;
    d.classList.add('on');
    setTimeout(function () { ta.focus(); }, 50);
  }
  function close() { var d = document.getElementById('fb-back'); if (d) d.classList.remove('on'); }

  function msg(t, ok) { var m = document.getElementById('fb-msg'); m.textContent = t; m.className = 'fb-msg ' + (ok ? 'ok' : 'ng'); }

  function send() {
    var d = document.getElementById('fb-back');
    var text = d.querySelector('#fb-text').value.trim();
    if (!text) return msg('内容を書いてください。', false);
    var lm = limitMsg(); if (lm) return msg(lm, false);
    var on = d.querySelector('#fb-types button.on');
    var c = ctxNow();
    var payload = {
      action: 'submit_feedback',
      type: on ? on.dataset.v : 'エラー',
      page: cfg.pageLabel || cfg.page,
      tab: c.tab || '',
      target: d.querySelector('#fb-target').value.trim().slice(0, 100),
      mode: c.mode || '',
      weight: (c.weight && d.querySelector('#fb-w').checked) ? String(c.weight).slice(0, 40) : '',
      text: text.slice(0, MAX_TEXT),
      hp: d.querySelector('#fb-hp').value,
      cid: cid(),
      ver: APP_VERSION,
      ua: (navigator.userAgent || '').slice(0, 200)
    };
    var btn = d.querySelector('#fb-send'); btn.disabled = true; msg('送信しています…', true);
    if (!cfg.api || typeof fetch !== 'function') { btn.disabled = false; return msg('送信先が設定されていません。', false); }
    fetch(cfg.api, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(payload) })
      .then(function (r) { return r.json(); })
      .then(function (res) {
        if (res && res.status === 'success') {
          var a = sentTimes(); a.push(Date.now()); ls(LIMIT_KEY, JSON.stringify(a));
          ls(DRAFT_KEY, null);
          d.querySelector('#fb-text').value = ''; d.querySelector('#fb-count').textContent = '0 / ' + MAX_TEXT;
          msg('送信しました。ありがとうございます。', true);
          setTimeout(close, 1500);
        } else {
          btn.disabled = false;
          msg((res && res.message) ? String(res.message) : '送れませんでした。時間をおいてもう一度お試しください。', false);
        }
      })
      .catch(function () { btn.disabled = false; msg('送れませんでした（通信できない状態かもしれません）。書いた内容はこの端末に残しています。', false); });
  }

  function button(label, tgt) {
    return '<button type="button" class="fb-item" onclick="event.stopPropagation();Feedback.open({target:' + esc(JSON.stringify(tgt || '')) + '})">' + esc(label || '💬 この項目のエラー・質問を送る') + '</button>';
  }

  window.Feedback = {
    init: function (o) { o = o || {}; cfg.api = o.api || cfg.api; cfg.page = o.page || cfg.page; cfg.pageLabel = o.pageLabel || ''; cfg.ctx = o.ctx || null; },
    open: open, close: close, button: button, _limitMsg: limitMsg, TYPES: TYPES, VERSION: APP_VERSION
  };
})();
