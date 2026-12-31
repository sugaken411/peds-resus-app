// 薬剤量の換算（作戦盤 index.html とポケット支援ツール pocket.html で共通）
// 投与量の単位（mg/kg, μg/kg, g/kg, mEq/kg, U/kg, mL/kg, mg/回 など）と
// 製剤の単位（mg, g, μg, mEq, U, %, mL）をそろえてから液量(mL)を出す。
// 単位がそろわない・数値でない場合は液量を出さない（誤った数字を出さないため）。
(function (g) {
  var MASS = { ng: 1e-6, 'μg': 1e-3, mcg: 1e-3, mg: 1, g: 1000 };
  function head(u) {
    u = String(u || '').trim().replace(/µ/g, 'μ');
    if (u === 'γ') return 'μg';
    var m = u.match(/^(ng|μg|mcg|mg|g|meq|u|単位|ml)/i);
    if (!m) return '';
    var h = m[1].toLowerCase();
    if (h === 'meq') return 'mEq'; if (h === 'u' || h === '単位') return 'U'; if (h === 'ml') return 'mL';
    return h === 'μg' ? 'μg' : h;
  }
  function toBase(v, u) {
    if (MASS[u] != null) return { v: v * MASS[u], dim: 'mass' };
    if (u === 'mEq' || u === 'U' || u === 'mL') return { v: v, dim: u };
    return null;
  }
  // 単発薬: 製剤1mLあたりの量（質量はmg）
  function singleConc(d) {
    var m = String(d.spec || '').replace(/％/g, '%').replace(/[０-９．]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).match(/^\s*[0-9.]+\s*(.*)$/);
    var pu = m ? m[1].trim() : '';
    // 製剤の液量が分からない（シートの製品容量が空）ときは1mLと仮定せず、液量を出さない
    if (!(d.concVol > 0)) return null;
    var vol = d.concVol;
    if (pu === '%') return { v: (d.concMg || 0) * 10, dim: 'mass', text: d.concMg + '%（' + fmt((d.concMg || 0) * 10, 3) + 'mg/mL）' };
    if (/^g$/i.test(pu)) return { v: (d.concMg || 0) / vol, dim: 'mass', text: fmt((d.concMg || 0) / vol, 3) + 'mg/mL' }; // GAS側でmg換算済み
    var h = head(pu); var b = toBase(d.concMg || 0, h);
    if (!b) return null;
    return { v: b.v / vol, dim: b.dim, text: fmt((d.concMg || 0) / vol, 3) + h + '/mL' };
  }
  function single(d, wt) {
    var u = String(d.unit || '');
    var perKg = /\/kg/.test(u);
    if (!(d.stdDose > 0) || (perKg && !(wt > 0))) return null;
    var dose = perKg ? d.stdDose * wt : d.stdDose;
    var capped = false;
    if (d.maxDose && d.maxDose < 9999 && dose > d.maxDose) { dose = d.maxDose; capped = true; }
    var du = head(u);
    // 「mg/kg/日」は1日量なので「mg/日」と出す（/kg と /回 だけ外す）
    var doseUnit = u.replace(/\/kg/, '').replace(/\/回$/, '');
    var mL = null; var c = singleConc(d); var db = toBase(dose, du);
    if (db && db.dim === 'mL') mL = db.v;
    else if (db && c && c.dim === db.dim && c.v > 0) mL = db.v / c.v;
    return { dose: dose, doseUnit: doseUnit, mL: mL, capped: capped, perKg: perKg, conc: c ? c.text : '' };
  }
  // 持続薬: 原液薬量の単位（mg/μg/U）。GASが amountUnit を返せばそれを優先
  function contAmountUnit(d) {
    if (d.amountUnit) return head(d.amountUnit);
    var t = (d.comp || '') + ' ' + (d.note || '');
    var m = t.match(/[0-9.]+\s*(mg|μg|µg|U|単位)/);
    if (m) return head(m[1]);
    return /^U\//.test(String(d.unit || '')) ? 'U' : 'mg';
  }
  // 持続薬の流量 mL/h（γ=μg/kg/min, ng/kg/min, mg/kg/h, μg/kg/h, U/kg/h に対応）
  function contRate(d, step, wt) {
    var u = String(d.unit || '').replace(/µ/g, 'μ');
    var perMin = /min/.test(u) || u.trim() === 'γ';
    var perKg = /kg/.test(u) || u.trim() === 'γ';
    if ((perKg && !(wt > 0)) || !(d.concMg > 0) || !(d.concVol > 0) || !(step > 0)) return null;
    var amt = toBase(d.concMg, contAmountUnit(d));
    var dz = toBase(step * (perKg ? wt : 1) * (perMin ? 60 : 1), head(u));
    if (!amt || !dz || amt.dim !== dz.dim) return null;
    return dz.v / (amt.v / d.concVol);
  }
  function contConcText(d) {
    if (!(d.concMg > 0) || !(d.concVol > 0)) return '';
    return fmt(d.concMg / d.concVol, 3) + contAmountUnit(d) + '/mL';
  }
  function fmt(n, dp) { if (!isFinite(n)) return '--'; return String(Number(n.toFixed(dp == null ? 2 : dp))); }
  g.DrugCalc = { single: single, contRate: contRate, contConcText: contConcText, contAmountUnit: contAmountUnit, singleConc: singleConc, head: head, fmt: fmt };
})(typeof window !== 'undefined' ? window : globalThis);
