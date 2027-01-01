// マスタ（スプレッドシートの薬剤・物品など）の受け取り前チェック。
// シートの見出しを誤って変えた・行を消した等で、GASが「成功」でも中身が空や欠けたデータを返すことがある。
// そのまま端末に保存すると、全員の端末の「前回の正しいデータ」が上書きされるので、
// 前回保存分と比べて大きく減っていたら新しいデータを使わず、前回分を使い続ける。
// ポケット（pocket.html）・作戦盤（briefing.html）・振り返り（debriefing.html）で共通。
(function (g) {
  // 項目ごとの「中身のある件数」。見出しが読めなくなると 0 になる値を数える
  function metrics(d) {
    d = d || {};
    var drugs = d.drugs || [];
    var n = function (a) { return Array.isArray(a) ? a.length : 0; };
    return {
      '薬剤': n(drugs),
      '単発薬の標準投与量': drugs.filter(function (x) { return x && x.type === '単発薬' && x.stdDose > 0; }).length,
      '持続薬の薬液濃度': drugs.filter(function (x) { return x && x.type === '持続薬' && x.concMg > 0 && x.concVol > 0; }).length,
      '物品': n(d.equipment),
      '物品の対象体重': (d.equipment || []).filter(function (x) { return x && (x.minW > 0 || (x.maxW > 0 && x.maxW < 999)); }).length,
      'セット': n(d.scenarios),
      '体格表': (d.weightMaster || []).filter(function (x) { return x && x.m_mid > 0; }).length,
      '成人データ': n(d.adult)
    };
  }
  // res: GASからの新しい応答、prev: 端末に保存済みの応答（なければ null）
  // 戻り値 { ok: true } か { ok: false, reason: '薬剤 118→0件' }
  function check(res, prev) {
    if (!res || res.status !== 'success') return { ok: false, reason: '応答がエラー' };
    var a = metrics(res);
    if (!prev || prev.status !== 'success') {
      // 初めての受け取り: 薬剤が1件もなければ使えない（保存しない）
      return a['薬剤'] > 0 ? { ok: true } : { ok: false, reason: '薬剤が0件' };
    }
    var b = metrics(prev), bad = [];
    Object.keys(b).forEach(function (k) {
      // 前回10件以上あったものが半分未満になったら異常とみなす（数件の削除・無効化は通す）
      if (b[k] >= 10 && a[k] < b[k] * 0.5) bad.push(k + ' ' + b[k] + '→' + a[k] + '件');
    });
    return bad.length ? { ok: false, reason: bad.join('、') } : { ok: true };
  }
  g.MasterGuard = { check: check, metrics: metrics };
})(typeof window !== 'undefined' ? window : globalThis);
