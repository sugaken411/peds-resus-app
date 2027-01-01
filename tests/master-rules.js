// マスタ（GAS の doGet 応答）の中身を確かめる決まり。
// tests/master-check.js（GitHub Actions で毎日と変更のたびに本番マスタを確認）から使う。ブラウザでも動く。
// errors: 直すべきもの（テストを失敗にする）、warns: 確認するとよいもの（一覧に出すだけ）
(function (g) {
  var PEDS_W = [3, 10, 20, 40, 70];
  function num(x) { return typeof x === 'number' && isFinite(x); }
  function kindOf(d) { return d.type || d.kind || ''; }
  function checkMaster(data, DC, MG, base) {
    var errors = [], warns = [];
    var E = function (m) { errors.push(m); }, W = function (m) { warns.push(m); };
    if (!data || data.status !== 'success') { E('マスタの応答がエラー: ' + (data && data.message)); return { errors: errors, warns: warns }; }
    // 1) 件数（シートの見出し変更・行の削除で大きく減っていないか）
    var m = MG.metrics(data);
    Object.keys(base || {}).forEach(function (k) { if (m[k] == null || m[k] < base[k]) E('件数が少なすぎます: ' + k + ' ' + m[k] + '件（' + base[k] + '件以上のはず）'); });
    // 2) 薬剤の計算（小児は数体重、成人は50kg）
    function drugs(list, ws, label) {
      var seen = {};
      list.filter(function (d) { return kindOf(d) === '単発薬' || kindOf(d) === '持続薬'; }).forEach(function (d) {
        var nm = label + '「' + (d.btnName || d.name) + '」';
        var key = kindOf(d) + '|' + d.btnName;
        if (seen[key]) E(nm + ': 同じ表示名が2つあります（お気に入り・セットで取り違える）'); seen[key] = 1;
        if (kindOf(d) === '単発薬') {
          if (!(d.stdDose > 0)) return; // 用量未設定は対象外
          ws.forEach(function (w) {
            var r = DC.single(d, w);
            if (!r) { W(nm + ': ' + w + 'kgで量を計算できません（単位 ' + d.unit + '）'); return; }
            if (!num(r.dose) || r.dose <= 0) E(nm + ': ' + w + 'kgの量が数値になりません');
            if (d.maxDose && d.maxDose < 9999 && r.dose > d.maxDose + 1e-9) E(nm + ': 上限 ' + d.maxDose + ' を超えています');
            if (r.mL != null) {
              if (!num(r.mL) || r.mL <= 0) E(nm + ': ' + w + 'kgの液量が数値になりません');
              else if (r.mL > (/mL/.test(d.unit) ? 5000 : 1000)) E(nm + ': ' + w + 'kgで液量 ' + DC.fmt(r.mL, 1) + 'mL（桁違いの可能性）');
              else if (r.mL > 100 && !/mL/.test(d.unit) && d.category !== '感染症・抗菌薬') W(nm + ': ' + w + 'kgで液量 ' + DC.fmt(r.mL, 1) + 'mL（多い。濃度・製品容量を確認）');
            }
          });
          if (d.category !== '感染症・抗菌薬' && DC.single(d, 10) && DC.single(d, 10).mL == null && !/mL/.test(d.unit)) W(nm + ': 液量(mL)が出ません（製品用量・製品容量・単位を確認）');
        } else {
          var steps = d.steps || [];
          if (!steps.length) { W(nm + ': 持続の段階（Step）がありません'); return; }
          steps.forEach(function (s) {
            var r = DC.contRate(d, s, ws[1] || ws[0]);
            if (r == null) { W(nm + ': ' + s + ' ' + d.unit + ' の流量を計算できません（薬量・総液量・単位を確認）'); return; }
            if (!num(r) || r <= 0) E(nm + ': 流量が数値になりません');
            else if (r > 500) E(nm + ': ' + s + ' ' + d.unit + ' で ' + DC.fmt(r, 1) + 'mL/h（桁違いの可能性）');
          });
        }
      });
    }
    drugs(data.drugs || [], PEDS_W, '小児');
    drugs(data.adult || [], [50], '成人');
    // 3) 物品の体重範囲
    (data.equipment || []).forEach(function (e) { if (e.minW > e.maxW) E('物品「' + e.name + ' ' + e.size + '」: 対象体重の下限が上限より大きい'); });
    (data.adult || []).filter(function (a) { return kindOf(a) === '物品'; }).forEach(function (e) { if (e.minW > e.maxW) E('成人物品「' + e.btnName + '」: 対象体重の下限が上限より大きい'); });
    // 4) 体格表（3%≦50%≦97%、月齢順に体重が大きく減らない）
    var prev = null;
    (data.weightMaster || []).forEach(function (r) {
      ['m', 'f'].forEach(function (s) { if (r[s + '_mid'] > 0 && !(r[s + '_low'] <= r[s + '_mid'] && r[s + '_mid'] <= r[s + '_high'])) E('体格表 ' + r.months + 'か月 ' + (s === 'm' ? '男子' : '女子') + ': 3%・50%・97%の順が逆'); });
      if (prev && r.months > prev.months && r.m_mid > 0 && prev.m_mid > 0 && r.m_mid < prev.m_mid * 0.9) E('体格表 ' + r.months + 'か月: 男子50%体重が前の月齢より1割以上小さい');
      prev = r;
    });
    // 5) セットの項目がマスタにあるか（ないとポケットで「マスタ未登録」）
    var names = {};
    (data.drugs || []).concat(data.equipment || []).forEach(function (d) { if (d.btnName) names[d.btnName] = 1; if (d.name) names[d.name] = 1; });
    (data.scenarios || []).forEach(function (s) { (s.items || []).forEach(function (it) { if (!names[String(it).trim()]) E('小児セット「' + s.name + '」: 「' + it + '」が薬剤・物品にありません'); }); });
    var an = {};
    (data.adult || []).forEach(function (a) { if (a.btnName) an[a.btnName] = 1; if (a.name) an[a.name] = 1; });
    (data.adult || []).filter(function (a) { return kindOf(a) === 'セット'; }).forEach(function (s) { (s.items || []).forEach(function (it) { if (!an[String(it).trim()]) E('成人セット「' + s.btnName + '」: 「' + it + '」が成人データにありません'); }); });
    // 6) 別の管理者の確認待ち（量・サイズの変更）
    (data.recentChanges || []).filter(function (x) { return x.pending; }).forEach(function (x) { W('確認待ち: ' + x.table + '「' + x.name + '」' + x.field + ' ' + (x.before || '（空）') + '→' + (x.after || '（空）') + '（' + x.date + '、マスタ編集で「確認した」を押す）'); });
    return { errors: errors, warns: warns, metrics: m };
  }
  g.MasterRules = { checkMaster: checkMaster };
  if (typeof module !== 'undefined') module.exports = g.MasterRules;
})(typeof window !== 'undefined' ? window : globalThis);
