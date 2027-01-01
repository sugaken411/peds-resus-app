// 成人データ（別ブック）のシート直接編集を控えと比べて記録する仕組みのテスト（node tests/gas-adult-snap.js）
const fs=require('fs'),vm=require('vm');
const st=v=>typeof v==='string'&&v[0]==="'"?v.slice(1):v;
function Sheet(name,rows){this.name=name;this.rows=rows;}
Sheet.prototype={getName(){return this.name},getLastRow(){return this.rows.length},getLastColumn(){return Math.max(0,...this.rows.map(r=>r.length))},getMaxColumns(){return Math.max(1,this.getLastColumn())},getMaxRows(){return Math.max(1,this.rows.length)},insertColumnAfter(){},insertColumnsAfter(){},insertRowsAfter(){},hideSheet(){},clearContents(){this.rows=[]},
 appendRow(r){this.rows.push(r.map(st))},
 getDataRange(){return this.getRange(1,1,this.rows.length,this.getLastColumn())},
 getRange(r,c,nr=1,nc=1){const s=this;return{getSheet:()=>s,getRow:()=>r,getColumn:()=>c,getNumRows:()=>nr,getNumColumns:()=>nc,getValues(){const o=[];for(let i=0;i<nr;i++){const row=[];for(let j=0;j<nc;j++)row.push((s.rows[r-1+i]||[])[c-1+j]??'');o.push(row)}return o},
  setValue(v){while(s.rows.length<r)s.rows.push([]);s.rows[r-1][c-1]=st(v)},setValues(v){v.forEach((row,i)=>row.forEach((x,j)=>{while(s.rows.length<r+i)s.rows.push([]);s.rows[r-1+i][c-1+j]=st(x)}))}}}};
const H=['モード','カテゴリ','種別','表示名','標準投与量','備考','無効'];
const adult=new Sheet('成人データ',[H,['成人','x','単発薬','A薬',1,'n',''],['成人','x','単発薬','B薬',2,'m',''],['成人','x','セット','S1','','','']]);
const adultBook={getSheetByName:n=>n==='成人データ'?adult:null};
const ss={sheets:{},getSheetByName(n){return this.sheets[n]||null},insertSheet(n){return this.sheets[n]=new Sheet(n,[])}};
const cache={};
const ctx={SpreadsheetApp:{getActiveSpreadsheet:()=>ss,openById:()=>adultBook,flush(){}},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>cache[k]=v})},
 Utilities:{formatDate:(d,tz,f)=>'2027/01/02 09:00:00'},console};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(process.argv[2]||require("path").join(__dirname,"..","gas","Code.gs"),'utf8'),ctx);
let f=0;const ok=(c,m)=>{console.log((c?'ok  ':'NG  ')+m);if(!c)f++};
const run=()=>{for(const k in cache)delete cache[k];vm.runInContext("adultSnapCheck_(null,{})",ctx)};
run(); ok(ss.sheets['_成人データの控え']&&ss.sheets['_成人データの控え'].rows.length===4&&!ss.sheets['マスタ変更履歴'],'初回は控えを作るだけ');
run(); ok(!ss.sheets['マスタ変更履歴'],'変わっていなければ記録しない');
adult.rows[1][4]=1.5; adult.rows[2][5]='mm';
run(); let h=ss.sheets['マスタ変更履歴']; const hh=h.rows[0]; const g=(r,n)=>r[hh.indexOf(n)];
ok(h.rows.length===3,'2か所の変更を2行 ('+(h.rows.length-1)+')');
ok(g(h.rows[1],'操作')==='シートで修正'&&g(h.rows[1],'名前')==='A薬'&&g(h.rows[1],'項目')==='標準投与量'&&g(h.rows[1],'変更前')==='1'&&g(h.rows[1],'変更後')==='1.5'&&g(h.rows[1],'要確認')==='◯','量の変更は要確認 '+h.rows[1].join('|'));
ok(g(h.rows[2],'項目')==='備考'&&g(h.rows[2],'要確認')==='','備考は要確認にしない');
ok(g(h.rows[1],'表')==='成人データ'&&/編集者不明/.test(g(h.rows[1],'編集者')),'表・編集者');
run(); ok(h.rows.length===3,'同じ変更を二度記録しない');
// 行の挿入（並びがずれても名前で対応）＋削除
adult.rows.splice(1,0,['成人','x','単発薬','C薬',3,'','']); adult.rows=adult.rows.filter(r=>r[3]!=='B薬');
run(); const ops=h.rows.slice(3).map(r=>g(r,'操作')+':'+g(r,'名前'));
ok(ops.length===2&&ops.includes('シートで追加:C薬')&&ops.includes('シートで削除:B薬'),'追加・削除 '+ops.join(','));
// 無効列
adult.rows[1][6]='◯'; run(); ok(g(h.rows[h.rows.length-1],'項目')==='無効'&&g(h.rows[h.rows.length-1],'要確認')==='◯','無効の変更は要確認');
// 見出し
adult.rows[0][5]='メモ'; run(); ok(h.rows.slice(-2).some(r=>g(r,'操作')==='シートで見出しを変更'),'見出しの変更');
// 2分以内は見ない
adult.rows[1][4]=9; vm.runInContext("adultSnapCheck_(null,{})",ctx); const n1=h.rows.length; ok(cache['adult_snap_t'],'2分の間隔');
vm.runInContext("adultSnapCheck_(null,{force:true,noLock:true})",ctx); ok(h.rows.length===n1+1,'保存前は間隔に関係なく確認');
process.exit(f?1:0);
