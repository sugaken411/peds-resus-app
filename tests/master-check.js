// 本番マスタ（スプレッドシート → GAS）の中身を確かめる: node tests/master-check.js [保存したJSONファイル]
// ファイルを渡さなければ pocket.html の GAS_API_URL から取る。直すべきものがあれば終了コード1。
// GitHub Actions（.github/workflows/check.yml）で毎朝と変更のたびに動き、結果はその実行の「Summary」に出る。
const fs = require('fs'), path = require('path'), vm = require('vm');
const ROOT = path.join(__dirname, '..');
const ctx = {}; vm.createContext(ctx);
['js/drugcalc.js', 'js/master-guard.js', 'tests/master-rules.js'].forEach(f => vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), ctx, { filename: f }));
const base = JSON.parse(fs.readFileSync(path.join(__dirname, 'master-baseline.json'), 'utf8')); delete base._説明;
async function load() {
  if (process.argv[2]) return JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
  const url = (fs.readFileSync(path.join(ROOT, 'pocket.html'), 'utf8').match(/const GAS_API_URL = "([^"]+)"/) || [])[1];
  let last;
  for (let i = 0; i < 3; i++) { // GAS は起動が遅いことがあるので3回まで
    try { const res = await fetch(url + '?t=' + Date.now(), { redirect: 'follow' }); const t = await res.text(); return JSON.parse(t); }
    catch (e) { last = e; await new Promise(r => setTimeout(r, 10000)); }
  }
  throw last;
}
(async () => {
  let data;
  try { data = await load(); } catch (e) { console.log('マスタを取得できませんでした: ' + e.message); process.exit(1); }
  const r = ctx.MasterRules.checkMaster(data, ctx.DrugCalc, ctx.MasterGuard, base);
  const lines = [`# マスタの確認（データ処理の版 ${data.gasVersion || '不明'}）`, '', '件数: ' + Object.entries(r.metrics || {}).map(([k, v]) => `${k} ${v}`).join('、'), '',
    `## 直すもの ${r.errors.length}件`, ...(r.errors.length ? r.errors.map(x => '- ' + x) : ['なし']), '',
    `## 確認するとよいもの ${r.warns.length}件`, ...(r.warns.length ? r.warns.map(x => '- ' + x) : ['なし'])];
  console.log(lines.join('\n'));
  if (process.env.GITHUB_STEP_SUMMARY) fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY, lines.join('\n') + '\n');
  process.exit(r.errors.length ? 1 : 0);
})();
