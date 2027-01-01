// 自動テスト（依存パッケージなし）: node tests/run.js
// 1) 薬剤量の換算 js/drugcalc.js  2) マスタの受け取りチェック js/master-guard.js
// 3) 版数のそろい（js/version.js と pocket-sw.js、GAS の先頭と GAS_VERSION）  4) 画面が読むJSと保存一覧のファイルがあるか
// 5) gas/Code.gs が文法として読めるか（貼り付け前に壊れていないか）
const fs = require('fs'), path = require('path'), vm = require('vm');
const ROOT = path.join(__dirname, '..');
const read = f => fs.readFileSync(path.join(ROOT, f), 'utf8');
const ctx = {}; vm.createContext(ctx);
['js/drugcalc.js', 'js/master-guard.js', 'js/version.js', 'tests/master-rules.js'].forEach(f => vm.runInContext(read(f), ctx, { filename: f }));
const DC = ctx.DrugCalc, MG = ctx.MasterGuard;
let fail = 0, n = 0;
function ok(c, m) { n++; if (!c) { fail++; console.log('NG  ' + m); } }
const near = (a, b, t = 1e-6) => a != null && Math.abs(a - b) <= t * Math.max(1, Math.abs(b));
function single(d, w) { return DC.single(Object.assign({ concVol: 1, maxDose: 9999 }, d), w); }

// ---- 1) 単発薬 ----
let r = single({ spec: '1mg', concMg: 1, concVol: 1, stdDose: 0.01, unit: 'mg/kg', maxDose: 1 }, 10);
ok(near(r.dose, 0.1) && near(r.mL, 0.1), 'アドレナリン 0.01mg/kg 1mg/mL 10kg → 0.1mg 0.1mL');
r = single({ spec: '1mg', concMg: 1, concVol: 10, stdDose: 0.01, unit: 'mg/kg', maxDose: 1 }, 10);
ok(near(r.mL, 1), '10倍希釈（1mg/10mL）10kg → 1mL');
r = single({ spec: '1mg', concMg: 1, concVol: 1, stdDose: 0.01, unit: 'mg/kg', maxDose: 1 }, 150);
ok(r.capped && near(r.dose, 1), '上限で頭打ち（150kg → 1mg）');
r = single({ spec: '0.5mg', concMg: 0.5, concVol: 1, stdDose: 20, unit: 'μg/kg', maxDose: 500 }, 10);
ok(near(r.dose, 200) && near(r.mL, 0.4), 'アトロピン 20μg/kg 0.5mg/mL 10kg → 0.4mL');
r = single({ spec: '20%', concMg: 20, concVol: 20, stdDose: 0.5, unit: 'g/kg' }, 10);
ok(near(r.mL, 25), '20%ブドウ糖 0.5g/kg 10kg → 25mL（%=g/100mL）');
r = single({ spec: '1g', concMg: 1000, concVol: 10, stdDose: 50, unit: 'mg/kg' }, 10);
ok(near(r.mL, 5), 'g 製剤（GASでmg換算済み 1000mg/10mL）50mg/kg 10kg → 5mL');
r = single({ spec: '20mEq', concMg: 20, concVol: 20, stdDose: 1, unit: 'mEq/kg' }, 10);
ok(near(r.mL, 10), 'mEq 1mEq/kg 20mEq/20mL 10kg → 10mL');
r = single({ spec: '-', concMg: 0, concVol: 0, stdDose: 20, unit: 'mL/kg', maxDose: 1000 }, 60);
ok(near(r.mL, 1000) && r.capped, '生食 20mL/kg 60kg → 上限1000mL');
r = single({ spec: '10mg', concMg: 10, concVol: 0, stdDose: 0.1, unit: 'mg/kg' }, 10);
ok(r && r.mL == null, '製品容量が空なら液量を出さない（1mLと仮定しない）');
r = single({ spec: '10mg', concMg: 10, concVol: 2, stdDose: 0.1, unit: 'mg/kg' }, 0);
ok(r === null, '体重なしの mg/kg は計算しない');
r = single({ spec: '5mg', concMg: 5, concVol: 1, stdDose: 5, unit: 'mg/回' }, 0);
ok(near(r.dose, 5) && near(r.mL, 1) && r.doseUnit === 'mg', '体重によらない mg/回 → 5mg 1mL');
r = single({ spec: '100mg', concMg: 100, concVol: 10, stdDose: 30, unit: 'mg/kg/日' }, 10);
ok(r.doseUnit === 'mg/日' && near(r.dose, 300), '1日量 mg/kg/日 → mg/日 と表示');
r = single({ spec: '10U', concMg: 10, concVol: 1, stdDose: 0.1, unit: 'mg/kg' }, 10);
ok(r.mL == null, '単位が合わない（U 製剤に mg/kg）は液量を出さない');
ok(DC.head('µg/kg') === 'μg' && DC.head('γ') === 'μg' && DC.head('単位/kg') === 'U', '単位の読み（µ/γ/単位）');

// ---- 持続薬 ----
const cont = d => Object.assign({ concVol: 50 }, d);
ok(near(DC.contRate(cont({ concMg: 150, comp: '150mg+生食で50mL', unit: 'γ' }), 5, 10), 1), 'γ: 150mg/50mL 5γ 10kg → 1mL/h');
ok(near(DC.contRate(cont({ concMg: 50, comp: '50mg', unit: 'mg/kg/h' }), 0.1, 10), 1), 'mg/kg/h: 50mg/50mL 0.1 10kg → 1mL/h');
ok(near(DC.contRate(cont({ concMg: 500, comp: '500μg', unit: 'μg/kg/h' }), 1, 10), 1), 'μg/kg/h: 500μg/50mL 1 10kg → 1mL/h');
ok(near(DC.contRate(cont({ concMg: 50, comp: '50U', unit: 'U/kg/h' }), 0.1, 10), 1), 'U/kg/h: 50U/50mL 0.1 10kg → 1mL/h');
ok(near(DC.contRate(cont({ concMg: 1, comp: '1mg', unit: 'ng/kg/min' }), 10, 10), 0.3), 'ng/kg/min: 1mg/50mL 10 10kg → 0.3mL/h');
ok(near(DC.contRate(cont({ concMg: 20, comp: '20U', unit: 'U/h' }), 2, 0), 5), '体重によらない U/h: 20U/50mL 2U/h → 5mL/h');
ok(DC.contRate(cont({ concMg: 150, comp: '150mg', unit: 'γ' }), 5, 0) === null, '体重なしの γ は計算しない');
ok(DC.contRate(cont({ concMg: 50, comp: '50U', unit: 'mg/kg/h' }), 0.1, 10) === null, '薬量の単位と処方単位が合わなければ計算しない');

// ---- 2) マスタの受け取りチェック ----
const mk = (nd, dose = 0.1) => ({ status: 'success', drugs: Array.from({ length: nd }, (_, i) => ({ type: i % 4 ? '単発薬' : '持続薬', stdDose: dose, concMg: 1, concVol: 1 })), equipment: Array.from({ length: 20 }, (_, i) => ({ minW: i, maxW: i + 3 })), scenarios: [], weightMaster: [], adult: [] });
ok(MG.check(mk(40), mk(40)).ok, '同じ件数は受け取る');
ok(MG.check(mk(36), mk(40)).ok, '1割減は受け取る（行の削除・無効化）');
ok(!MG.check(mk(0), mk(40)).ok, '薬剤0件は受け取らない');
ok(!MG.check(mk(40, 0), mk(40)).ok, '標準投与量が全部0（見出しが読めない）は受け取らない');
ok(!MG.check(mk(0), null).ok && MG.check(mk(5), null).ok, '初回: 0件は受け取らない、1件以上は受け取る');
ok(!MG.check({ status: 'error' }, mk(40)).ok, 'エラー応答は受け取らない');

// ---- 3) 版数のそろい ----
const sw = read('pocket-sw.js'), swV = (sw.match(/const VERSION = '([^']+)'/) || [])[1];
ok(swV === 'pocket-' + ctx.APP_VERSION, `pocket-sw.js の VERSION（${swV}）と js/version.js（${ctx.APP_VERSION}）をそろえる`);
const gas = read('gas/Code.gs');
const gHead = (gas.match(/^\/\/ バージョン: (V[0-9.]+)/m) || [])[1], gVar = (gas.match(/var GAS_VERSION = '([^']+)'/) || [])[1];
ok(gHead && gHead === gVar, `gas/Code.gs 先頭の版（${gHead}）と GAS_VERSION（${gVar}）をそろえる`);

// ---- 4) ファイルのそろい ----
const files = JSON.parse((sw.match(/const FILES = (\[[^\]]*\])/) || [])[1].replace(/'/g, '"'));
files.forEach(f => ok(fs.existsSync(path.join(ROOT, f)), 'pocket-sw.js の保存一覧にあるファイルがない: ' + f));
fs.readdirSync(ROOT).filter(f => f.endsWith('.html')).forEach(h => {
  const src = read(h);
  for (const m of src.matchAll(/app-version">(v[^<]*)</g)) ok(m[1] === ctx.APP_VERSION, `${h} の版の表示（${m[1]}）が js/version.js（${ctx.APP_VERSION}）と違う`);
  for (const m of src.matchAll(/<script[^>]+src="([^"]+)"/g)) if (!/^https?:/.test(m[1])) ok(fs.existsSync(path.join(ROOT, m[1])), `${h} が読むJSがない: ${m[1]}`);
  for (const m of src.matchAll(/<script(?![^>]*src=)[^>]*>([\s\S]*?)<\/script>/g)) { try { new vm.Script(m[1], { filename: h }); } catch (e) { ok(false, `${h} の画面内スクリプトに文法エラー: ${e.message}`); } }
});

// ---- 5) GAS の文法 ----
try { new vm.Script(gas, { filename: 'gas/Code.gs' }); ok(true, ''); } catch (e) { ok(false, 'gas/Code.gs に文法エラー: ' + e.message); }

// ---- 決まりの自己テスト（壊れたマスタを見つけられるか） ----
const bad = { status: 'success', drugs: [{ type: '単発薬', btnName: 'A', stdDose: 0.1, unit: 'mg/kg', concMg: 0.001, concVol: 100, spec: '0.001mg', maxDose: 9999 }, { type: '単発薬', btnName: 'A', stdDose: 0, unit: 'mg/kg' }], equipment: [{ name: '管', size: '3', minW: 10, maxW: 5 }], scenarios: [{ name: 'RSI', items: ['A', 'サクシン'] }], weightMaster: [{ months: 0, m_low: 3, m_mid: 2, m_high: 4 }], adult: [] };
const br = ctx.MasterRules.checkMaster(bad, DC, MG, { '薬剤': 10 });
['件数が少なすぎます', '同じ表示名', '桁違い', '下限が上限より大きい', '順が逆', 'サクシン'].forEach(k => ok(br.errors.some(e => e.indexOf(k) >= 0), '確認ルールが見つけるはず: ' + k));

console.log(`${n - fail}/${n} 合格`);
process.exit(fail ? 1 : 0);
