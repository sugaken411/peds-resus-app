// バージョン: V6.69 (成人データのシート直接編集も記録。投稿は公開せず管理者が確かめてマスタに反映)
// ※このファイルはリポジトリ管理用のミラーです。実際の反映には
//   script.google.com のプロジェクトに貼り付けて「新しいデプロイ」または
//   既存デプロイの「新バージョン」として公開する必要があります。

// 画面（ポケットの資料タブ）に「データ処理の版」として出す。このファイルの先頭のバージョンと同じにする
var GAS_VERSION = 'V6.69';

function sendAdminEmail(subject, body) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;
    var sheet = ss.getSheetByName('マスタ＿管理') || ss.getSheetByName('マスタ_管理');
    if (!sheet) return;
    var data = sheet.getDataRange().getValues();
    if (data.length > 1 && data[1].length > 0) {
      var email = data[1][0];
      if (email && String(email).indexOf('@') !== -1) {
        MailApp.sendEmail({
          to: String(email).trim(),
          subject: "[小児救急アプリ V6.23] " + subject,
          body: "システムからの通知:\n\n" + body
        });
      }
    }
  } catch (e) {
    Logger.log("管理者メール送信失敗: " + e.toString());
  }
}

function safeGet(row, hm, key) {
  if (hm && hm.hasOwnProperty(key) && hm[key] < row.length) {
    var val = row[hm[key]];
    return (val === null || val === undefined) ? '' : val;
  }
  return '';
}

// 「院内採用(有/無)」「常備_救命センター(有/無)」列を読み取る。
// 列が未入力（空欄）の行は「有」扱いとする（新規追加した列のため、
// 既存の全行にいきなり未採用/常備なしの警告バッジが出るのを避けるため）。
// 明示的に「無」と入力された行だけ警告バッジ対象になる。
function readStockFlags(r, hm) {
  var approvedVal = String(safeGet(r, hm, '院内採用(有/無)')).trim();
  var stockedVal = String(safeGet(r, hm, '常備_救命センター(有/無)')).trim();
  return { approved: approvedVal !== '無', stocked: stockedVal !== '無' };
}

// スプレッドシートが日付入力を自動でDate型に変換した場合、表示用にYYYY/MM/DD文字列へ正規化する
function formatDateVal(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Tokyo", "yyyy/MM/dd");
  return val;
}

// <input type="date">にそのままセットできるYYYY-MM-DD形式に正規化する
// （セルがDate型化されているとgetValuesはISO日時文字列を返し、date inputへの
//   代入が無効値として無視され、次回保存時に空欄で上書きされる原因になっていた）
function formatDateForInput(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Tokyo", "yyyy-MM-dd");
  if (!val) return '';
  return String(val).split('T')[0];
}

// <input type="time">にそのままセットできるHH:mm形式に正規化する
// （開始時間・終了時間のセルがTime型化されると同様にDateで返ってくるため）
function formatTimeForInput(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Tokyo", "HH:mm");
  if (!val) return '';
  var m = String(val).match(/(\d{1,2}):(\d{2})/);
  return m ? (m[1].length === 1 ? '0' + m[1] : m[1]) + ':' + m[2] : String(val);
}

function doGet(e) {
  var callback = e.parameter ? e.parameter.callback : null;
  try {
    var data = getMasterData();
    var result = JSON.stringify(data);
    if (callback) return ContentService.createTextOutput(callback + '(' + result + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return ContentService.createTextOutput(result).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    var errObj = JSON.stringify({ status: "error", message: err.toString() });
    sendAdminEmail("doGet内エラー", "エラー詳細:\n" + err.toString() + "\n\nスタックトレース:\n" + err.stack);
    if (callback) return ContentService.createTextOutput(callback + '(' + errObj + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
    return ContentService.createTextOutput(errObj).setMimeType(ContentService.MimeType.JSON);
  }
}

function getHeaderMap(sheet) {
  var map = {};
  if (!sheet) return map;
  var lastCol = sheet.getLastColumn();
  if (lastCol === 0) return map;
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var i = 0; i < headers.length; i++) {
    if (headers[i]) map[String(headers[i]).trim()] = i;
  }
  return map;
}

// 振り返りのタイムラインJSONから、スプレッドシート上で一括処理・
// ソート・フィルタしやすいよう「初回」の値だけを抜き出す。
// ・症例評価A〜F: 最も時刻の早いABCDEF評価(type==='eval')の各項目
// ・初回バイタル各項目: 時刻順に見て、その項目が最初に入力された値
//   （1件のバイタル登録に全項目が揃っているとは限らないため、
//   　項目ごとに独立して「最初に値が入った時刻」を探す）
// ・初回血液検査各項目: 同様に項目（検査名）ごとに最初の値を探す
function extractDebriefSummaryFields(timeline) {
  var result = {
    evalA: '', evalB: '', evalC: '', evalD: '', evalE: '', evalF: '',
    hr: '', spo2: '', rr: '', bpSys: '', bpDia: '', bt: '', loc: '', pews: '',
    ph: '', pco2: '', po2: '', hco3: '', be: '', lac: '', wbc: '', hb: '', plt: '', crp: ''
  };
  if (!timeline || timeline.length === 0) return result;

  var evalItems = timeline.filter(function(t) { return t.type === 'eval' && t.time; }).sort(function(a, b) { return String(a.time).localeCompare(String(b.time)); });
  if (evalItems.length > 0) {
    var first = evalItems[0];
    result.evalA = first.a || ''; result.evalB = first.b || ''; result.evalC = first.c || '';
    result.evalD = first.d || ''; result.evalE = first.e || ''; result.evalF = first.f || '';
  }

  var vitals = timeline.filter(function(t) { return t.cat === 'バイタル' && t.time; }).sort(function(a, b) { return String(a.time).localeCompare(String(b.time)); });
  var vitalMap = { hr: 'v-hr', spo2: 'v-spo2', rr: 'v-rr', bpSys: 'v-bps', bpDia: 'v-bpd', bt: 'v-bt', loc: 'v-jcs', pews: 'v-pews' };
  Object.keys(vitalMap).forEach(function(key) {
    var rawKey = vitalMap[key];
    for (var i = 0; i < vitals.length; i++) {
      var v = vitals[i].rawValues && vitals[i].rawValues[rawKey];
      if (v !== undefined && v !== null && v !== '') { result[key] = v; break; }
    }
  });

  var bloodTests = timeline.filter(function(t) { return t.cat === '血液検査' && t.time; }).sort(function(a, b) { return String(a.time).localeCompare(String(b.time)); });
  // マスタ＿検査の正式名称と完全一致させる（"BE (Base Excess)"と
  // "BE(ecf) (細胞外液基剰塩基)"のように前方一致だと紛れる項目があるため）
  var testMap = {
    ph: 'pH', pco2: 'pCO2', po2: 'pO2', hco3: 'HCO3-', be: 'BE (Base Excess)', lac: 'Lactate (乳酸値)',
    wbc: 'WBC (白血球数)', hb: 'Hb (ヘモグロビン)', plt: 'Plt (血小板数)', crp: 'CRP'
  };
  Object.keys(testMap).forEach(function(key) {
    var rawKey = 'test_' + testMap[key];
    for (var i = 0; i < bloodTests.length; i++) {
      var raw = bloodTests[i].rawValues || {};
      if (raw[rawKey] !== undefined && raw[rawKey] !== null && raw[rawKey] !== '') { result[key] = raw[rawKey]; break; }
    }
  });

  return result;
}

// タイムラインの生のフィールド名(v-hr, test_pH 等)を、スプレッドシート上で
// 読める日本語の項目名に変換する。血液・画像検査は元々マスタの正式名称が
// キーに含まれているので、prefix(test_/img_)を外すだけでよい。
var VITAL_FIELD_LABELS = { 'v-hr': 'HR', 'v-spo2': 'SpO2', 'v-rr': 'RR', 'v-bps': 'BP収縮', 'v-bpd': 'BP拡張', 'v-bp-mean': 'BP平均', 'v-bt': 'BT', 'v-jcs': '意識レベル', 'v-pews': 'PEWS', 'v-ox-fio2': 'FiO2', 'v-ox-device': '酸素デバイス' };
var EVAL_FIELD_LABELS = { a: '評価A(気道)', b: '評価B(呼吸)', c: '評価C(循環)', d: '評価D(意識)', e: '評価E(体表)', f: '評価F(家族対応)', g: '評価G(自由記載)' };

// 「タイムライン明細」シート（1事案1時点1項目=1行の正規化データ）を、
// 指定した事案(id)の分だけ最新のtimelineの内容で置き換える。
// 途中保存を何度も押しても重複が積み上がらないよう、その事案の既存行は
// 一旦すべて削除してから、現在のtimelineの内容で作り直す（差分更新はしない）。
function syncTimelineDetail(ss, id, timeline) {
  var headers = ['要請番号', '時刻', '区分', '項目名', '値'];
  var sheet = ensureSheetWithHeaders(ss, 'タイムライン明細', headers);
  var hm = getHeaderMap(sheet);
  var lastRow = sheet.getLastRow();
  var kept = [];
  if (lastRow > 1) {
    var existing = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    for (var i = 0; i < existing.length; i++) {
      if (safeGet(existing[i], hm, '要請番号') !== id) kept.push(existing[i]);
    }
  }

  var newRows = [];
  function addRow(time, cat, item, val) {
    if (val === undefined || val === null || val === '') return;
    var row = new Array(headers.length).fill('');
    row[hm['要請番号']] = id; row[hm['時刻']] = time; row[hm['区分']] = cat; row[hm['項目名']] = item; row[hm['値']] = val;
    newRows.push(row);
  }

  timeline.forEach(function(t) {
    if (t.type === 'eval') {
      Object.keys(EVAL_FIELD_LABELS).forEach(function(key) { addRow(t.time, '医学的評価', EVAL_FIELD_LABELS[key], t[key]); });
      return;
    }
    if (t.cat === 'バイタル' || t.cat === '血液検査' || t.cat === '画像・検査') {
      var raw = t.rawValues || {};
      Object.keys(raw).forEach(function(k) {
        if (k === 'temp') return; // 画像検査の一時項目リストは構造が異なるため対象外
        var label = k.indexOf('test_') === 0 ? k.substring(5)
          : k.indexOf('img_') === 0 ? k.substring(4)
          : (VITAL_FIELD_LABELS[k] || k);
        addRow(t.time, t.cat, label, raw[k]);
      });
    } else if (t.cat) {
      // 処置・薬剤・記事はテキストそのものが内容なので、区分名を項目名として1行にする
      addRow(t.time, t.cat, t.cat, t.contentText);
    }
  });

  var all = kept.concat(newRows);
  sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), headers.length).clearContent();
  if (all.length > 0) sheet.getRange(2, 1, all.length, headers.length).setValues(all);
}

// シートに指定した列見出しが無ければ、末尾に新しい列を追加してから
// 最新のヘッダーマップを返す（既存シートへの後付け列追加用）
function ensureColumn(sheet, columnName) {
  var hm = getHeaderMap(sheet);
  if (hm.hasOwnProperty(columnName)) return hm;
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  if (sheet.getMaxColumns() <= lastCol) sheet.insertColumnAfter(lastCol);
  sheet.getRange(1, lastCol + 1).setValue(columnName);
  return getHeaderMap(sheet);
}

function createRowData(headerMap, dataDict) {
  var row = new Array(Object.keys(headerMap).length).fill("");
  for (var key in dataDict) {
    if (headerMap.hasOwnProperty(key)) {
      row[headerMap[key]] = dataDict[key];
    }
  }
  return row;
}

// シートが無ければヘッダー付きで自動作成する（ポータル用シート向け）
function ensureSheetWithHeaders(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

function doPost(e) {
  try {
    var parsedPayload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. エラー報告
    if (parsedPayload.action === "report_client_error") {
      sendAdminEmail("フロントエンドエラー報告 (" + (parsedPayload.source || "不明") + ")", parsedPayload.errorInfo || "詳細不明");
      return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
    }

    // 2. 動的マスタ追加
    if (parsedPayload.action === "add_to_master") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      var target = parsedPayload.target; var val1 = parsedPayload.val1; var val2 = parsedPayload.val2 || "";
      if (!val1) throw new Error("登録する値が空です");
      var sheetAdmin = ss.getSheetByName('マスタ＿管理') || ss.getSheetByName('マスタ_管理');

      if (target === "keyword") {
        if (!sheetAdmin) throw new Error("マスタ管理シートが見つかりません");
        sheetAdmin.getRange(Math.max(sheetAdmin.getLastRow(), 1) + 1, 2).setValue(val1);
      }
      else if (target === "hospital") {
        if (!sheetAdmin) throw new Error("マスタ管理シートが見つかりません");
        var lastRow = Math.max(sheetAdmin.getLastRow(), 1);
        sheetAdmin.getRange(lastRow + 1, 3).setValue(val2 || "その他"); sheetAdmin.getRange(lastRow + 1, 4).setValue(val1);
      }
      else if (target === "ems") {
        if (!sheetAdmin) throw new Error("マスタ管理シートが見つかりません");
        var lastRow = Math.max(sheetAdmin.getLastRow(), 1);
        sheetAdmin.getRange(lastRow + 1, 5).setValue(val2 || "その他地域"); sheetAdmin.getRange(lastRow + 1, 6).setValue(val1);
      }
      else if (target === "staff") {
        var sheetStaff = ss.getSheetByName('マスタ＿スタッフ') || ss.getSheetByName('マスタースタッフ') || ss.getSheetByName('マスタ_スタッフ');
        if (!sheetStaff) throw new Error("スタッフマスタが見つかりません");
        var hm = getHeaderMap(sheetStaff);
        var newRow = createRowData(hm, { 'フルネーム(選択用)': val1, '表示名': val1, '氏名': val1, '姓': val1, '職種': val2 });
        sheetStaff.appendRow(newRow);
      }
      return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
    }

    // 3. 事案登録 (作戦盤用)
    if (parsedPayload.action === "peds_submit") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      var dbSheet = ss.getSheetByName('事案アーカイブ');
      if (!dbSheet) throw new Error("事案アーカイブシートが見つかりません");
      var hm = ensureColumn(dbSheet, '完全復元用JSON');
      var timestamp = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss");
      var p = parsedPayload.payload || {}; var pd = p.data || {}; var roles = p.staffRoles || {};

      var pedsData = dbSheet.getDataRange().getValues(); var pedsTargetRow = -1;
      if (pd["要請番号"]) {
        for (var pr = 1; pr < pedsData.length; pr++) { if (safeGet(pedsData[pr], hm, '要請番号') === pd["要請番号"]) { pedsTargetRow = pr + 1; break; } }
      }
      var existingPedsRow = (pedsTargetRow > -1) ? pedsData[pedsTargetRow - 1] : null;

      // submit_debriefと同様、送信値が空の項目は既存の保存済み値を維持する。
      // 復元処理が全項目をカバーしきれていない場合でも、再送信のたびに
      // 既存データが空欄で上書き消去されるのを防ぐための安全策。
      function keepIfEmptyPeds(newVal, colName) {
        if (newVal !== '' && newVal !== undefined && newVal !== null) return newVal;
        if (existingPedsRow) { var old = safeGet(existingPedsRow, hm, colName); if (old) return old; }
        return '';
      }

      // 復元漏れがあっても次回開いたときに完全復元できるよう、送信された
      // appStateの生データをJSON列にもフル保存しておく（画面の各表示文字列は
      // 人間が読む要約であり、そこから逆算復元するのは不正確・不安定なため）
      var fullStateJson = JSON.stringify(p);

      var dataDict = {
        '分野区分': '小児', '保存日時': timestamp, '要請番号': pd["要請番号"] || '',
        '搬入日': keepIfEmptyPeds(pd["日付"] || '', '搬入日'),
        '事案種別': keepIfEmptyPeds(pd["事案種別"] || '', '事案種別'),
        '紹介元医療機関': keepIfEmptyPeds(pd["紹介元"] || '', '紹介元医療機関'),
        '年齢/月齢': keepIfEmptyPeds(p.ageText || '', '年齢/月齢'),
        '性別': keepIfEmptyPeds(pd["性別"] || '', '性別'),
        '計算体重': keepIfEmptyPeds(p.weight || '', '計算体重'),
        '目安身長': keepIfEmptyPeds(p.height || '', '目安身長'),
        'キーワード': keepIfEmptyPeds((p.keywords || []).join(', '), 'キーワード'),
        '概要・経過': keepIfEmptyPeds(pd["概要"] || '', '概要・経過'),
        '搬入前処置': keepIfEmptyPeds(pd["搬入前処置"] || '', '搬入前処置'),
        'AMPL': keepIfEmptyPeds(pd["AMPL"] || '', 'AMPL'),
        'PAT': keepIfEmptyPeds(pd["PAT"] || '', 'PAT'),
        'バイタル': keepIfEmptyPeds(pd["バイタル"] || '', 'バイタル'),
        'PEWS': keepIfEmptyPeds(pd["PEWS"] || '', 'PEWS'),
        '統括': keepIfEmptyPeds((roles.leader || []).join(', '), '統括'),
        '気道管理': keepIfEmptyPeds((roles.airway || []).join(', '), '気道管理'),
        '胸骨圧迫': keepIfEmptyPeds((roles.cpr || []).join(', '), '胸骨圧迫'),
        'ルート・薬剤': keepIfEmptyPeds((roles.route || []).join(', '), 'ルート・薬剤'),
        '記録': keepIfEmptyPeds((roles.record || []).join(', '), '記録'),
        'その他役割': keepIfEmptyPeds((roles.other || []).join(', '), 'その他役割'),
        '想定シナリオ・薬剤物品詳細': keepIfEmptyPeds(pd["プロトコル詳細"] || '', '想定シナリオ・薬剤物品詳細'),
        '完全復元用JSON': fullStateJson
      };
      // 要請番号が既存行と一致する場合は追記ではなく上書き更新する。
      // 常にappendRowしていたため、同じ事案を開き直して再送信するだけで
      // （URLからの復元＋再送信、二重送信など）事案アーカイブ検索に
      // 全く同じ内容の行が2件以上並ぶ原因になっていた。
      var newRow = createRowData(hm, dataDict);
      if (pedsTargetRow > -1) dbSheet.getRange(pedsTargetRow, 1, 1, newRow.length).setValues([newRow]);
      else dbSheet.appendRow(newRow);
      return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
    }

    // 事案の論理削除（検索コンソールから）。行は消さず「削除日時」列に日時を入れるだけ。
    // 復元はシートの「削除日時」セルを空にすればよい。
    if (parsedPayload.action === "delete_case") {
      var delId = String(parsedPayload.id || '').trim();
      if (!delId) throw new Error("要請番号が指定されていません");
      // アカウントの仕組みが有効（スクリプトプロパティ FIREBASE_API_KEY あり）なら、
      // 「アカウント権限」シートで 管理者/削除可 の人だけ削除できる。無効の間は従来どおり
      var delWho = '';
      if (authEnabled_()) {
        var delAcc = verifyAccount_(parsedPayload.idToken);
        if (!delAcc) return jsonOut_({ status: "error", code: "login_required", message: "削除するにはログインが必要です" });
        if (!delAcc.emailVerified) return jsonOut_({ status: "error", code: "email_unverified", message: "メールアドレスの確認が済んでいません（届いた確認メールのリンクを開いてください）" });
        var delRole = accountRole_(ss, delAcc.email);
        if (roleRank_(delRole) < 2) return jsonOut_({ status: "error", code: "forbidden", message: "事案を削除できるのは「管理者」以上のアカウントだけです（上位管理者に権限の変更を頼んでください）" });
        delWho = delAcc.email;
      }
      var delSheet = ss.getSheetByName('事案アーカイブ');
      if (!delSheet) throw new Error("事案アーカイブが見つかりません");
      var hmDel = ensureColumn(delSheet, '削除日時');
      if (delWho) hmDel = ensureColumn(delSheet, '削除者');
      var delData = delSheet.getDataRange().getValues(); var delCount = 0;
      var delStamp = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss");
      for (var dr = 1; dr < delData.length; dr++) {
        if (String(safeGet(delData[dr], hmDel, '要請番号')) === delId) {
          delSheet.getRange(dr + 1, hmDel['削除日時'] + 1).setValue(delStamp); delCount++;
          if (delWho) delSheet.getRange(dr + 1, hmDel['削除者'] + 1).setValue(delWho);
        }
      }
      if (delCount === 0) throw new Error("該当する事案が見つかりません");
      return ContentService.createTextOutput(JSON.stringify({ status: "success", deleted: delCount })).setMimeType(ContentService.MimeType.JSON);
    }

    // 4. 事案アーカイブ検索
    if (parsedPayload.action === "fetch_history") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      var dbSheet = ss.getSheetByName('事案アーカイブ');
      if (!dbSheet) throw new Error("事案アーカイブが見つかりません");
      var hm = getHeaderMap(dbSheet); var data = dbSheet.getDataRange().getValues(); var results = [];
      var sMonth = parsedPayload.month || ""; var sStaff = parsedPayload.staff || ""; var sKw = parsedPayload.keyword || "";
      var sStatus = parsedPayload.debriefStatus || ""; // "完了" | "未完了" | ""(全て)
      // exactId: 要請番号が完全一致する1件だけ（作戦盤の復元・振り返りのURL読込用）。
      //   振り返りの集計もその事案の行だけにして軽くする。
      // lite: 一覧用。復元用JSON（完全復元用JSON）を返さない（一覧では使わず、通信量の大半を占めるため）
      var sExact = String(parsedPayload.exactId || '').trim();
      var sLite = !!parsedPayload.lite;

      // 振り返り状況を要請番号ごとに1回だけ集計（完了ステータスの事案IDセットを作成）
      // ついでに、振り返りのタイムラインJSONから実際に投与された薬剤名も
      // 事案ごとに集計しておく（検索コンソールで「使用した薬剤で検索」を
      // 可能にするため。用量までは検索対象にせず薬剤名のみで十分という判断）。
      var debriefStatusMap = {};
      var debriefDrugsMap = {};
      var debriefTitleMap = {};
      var debriefStaffMap = {}; // 振り返り側のスタッフ（実対応・参加・記録者）
      try {
        var debriefSheetForStatus = ss.getSheetByName('振り返りアーカイブ');
        if (debriefSheetForStatus) {
          var hmDebriefStatus = getHeaderMap(debriefSheetForStatus);
          var debriefValsForStatus = debriefSheetForStatus.getDataRange().getValues();
          for (var j = 1; j < debriefValsForStatus.length; j++) {
            var dRowS = debriefValsForStatus[j];
            var dIdS = safeGet(dRowS, hmDebriefStatus, '要請番号');
            if (sExact && String(dIdS) !== sExact) continue;
            var dStatusS = String(safeGet(dRowS, hmDebriefStatus, 'ステータス')).trim();
            if (dIdS) debriefStatusMap[dIdS] = dStatusS === '完了' ? '完了' : '未完了';
            if (dIdS) { var dStaffS = [safeGet(dRowS, hmDebriefStatus, '実際の対応スタッフ'), safeGet(dRowS, hmDebriefStatus, '参加スタッフ'), safeGet(dRowS, hmDebriefStatus, '記録者')].join(','); debriefStaffMap[dIdS] = dStaffS; }
            if (dIdS) { var dTitleS = String(safeGet(dRowS, hmDebriefStatus, 'タイトル')).trim(); if (dTitleS) debriefTitleMap[dIdS] = dTitleS; }
            if (dIdS) {
              try {
                var tlJson = safeGet(dRowS, hmDebriefStatus, 'タイムラインJSON');
                if (tlJson) {
                  var tlParsed = JSON.parse(tlJson);
                  var drugNames = tlParsed.filter(function(t) { return t.cat === '薬剤' && t.contentText; })
                    .map(function(t) { return String(t.contentText).split(' ')[0]; });
                  if (drugNames.length > 0) {
                    var existing = debriefDrugsMap[dIdS] ? debriefDrugsMap[dIdS].split(',') : [];
                    var merged = existing.concat(drugNames).filter(function(v, idx, arr) { return arr.indexOf(v) === idx; });
                    debriefDrugsMap[dIdS] = merged.join(',');
                  }
                }
              } catch (eTl) { /* 個別事案のJSON壊れは無視して続行 */ }
            }
          }
        }
      } catch (eStatus) { Logger.log("振り返り状況集計エラー: " + eStatus.toString()); }

      for (var i = 1; i < data.length; i++) {
        var row = data[i]; var id = safeGet(row, hm, '要請番号'); var rawDate = safeGet(row, hm, '搬入日'); var date = formatDateVal(rawDate); var summary = safeGet(row, hm, '概要・経過'); var keywords = safeGet(row, hm, 'キーワード');
        if (sExact && String(id) !== sExact) continue;
        if (String(safeGet(row, hm, '削除日時')).trim()) continue; // 論理削除済みは検索に出さない
        var title = debriefTitleMap[id] || '';
        if (sKw && id.indexOf(sKw) === -1 && summary.indexOf(sKw) === -1 && keywords.indexOf(sKw) === -1 && title.indexOf(sKw) === -1) continue;
        // 「搬入日」セルがDate型化されている場合、rawDate(Dateオブジェクト)を
        // そのままString()化すると toString() 形式("Wed Aug 02 2026...")になり、
        // "yyyy-MM"形式の検索キーワードと絶対に一致しないため月検索が機能していなかった。
        // 既にyyyy/MM/dd文字列へ正規化済みの date を使う。
        if (sMonth && String(date).replace(/\//g, '-').indexOf(sMonth) === -1) continue;
        // 「対応スタッフ」検索：sStaffパラメータはこれまで受け取るだけで
        // 一切フィルタに使われておらず、常に無効化されていた。
        // ラベル・オートコンプリートの内容から、ブリーフィングで役割分担された
        // スタッフ（統括/気道管理/胸骨圧迫/ルート・薬剤/記録）を検索する項目と判断し実装。
        if (sStaff) {
          var rolesStr = [safeGet(row, hm, '統括'), safeGet(row, hm, '気道管理'), safeGet(row, hm, '胸骨圧迫'), safeGet(row, hm, 'ルート・薬剤'), safeGet(row, hm, '記録')].join(',');
          if (rolesStr.indexOf(sStaff) === -1) continue;
        }
        var debriefStatus = debriefStatusMap.hasOwnProperty(id) ? debriefStatusMap[id] : '未入力';
        if (sStatus && sStatus !== debriefStatus) continue;
        results.push({
          id: id, title: title, date: date, age: safeGet(row, hm, '年齢/月齢'), weight: safeGet(row, hm, '計算体重'), sex: safeGet(row, hm, '性別'), summary: summary, keywords: keywords, preTx: safeGet(row, hm, '搬入前処置'), protocol: safeGet(row, hm, '想定シナリオ・薬剤物品詳細'), vitals: safeGet(row, hm, 'バイタル'), pat: safeGet(row, hm, 'PAT'), caseType: safeGet(row, hm, '事案種別'), facility: safeGet(row, hm, '紹介元医療機関'), debriefStatus: debriefStatus,
          roles: { leader: safeGet(row, hm, '統括'), airway: safeGet(row, hm, '気道管理'), cpr: safeGet(row, hm, '胸骨圧迫'), route: safeGet(row, hm, 'ルート・薬剤'), record: safeGet(row, hm, '記録') },
          fullState: sLite ? '' : safeGet(row, hm, '完全復元用JSON'),
          usedDrugs: debriefDrugsMap[id] || '',
          debriefStaffs: debriefStaffMap[id] || ''
        });
      }
      results.reverse();
      if (results.length === 0) return ContentService.createTextOutput(JSON.stringify({ status: "not_found" })).setMimeType(ContentService.MimeType.JSON);
      return ContentService.createTextOutput(JSON.stringify({ status: "success", results: results })).setMimeType(ContentService.MimeType.JSON);
    }

    // 5. デブリーフィング取得
    if (parsedPayload.action === "fetch_debrief") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      var dbSheet = ss.getSheetByName('振り返りアーカイブ');
      if (!dbSheet) throw new Error("振り返りアーカイブが見つかりません");
      var hm = getHeaderMap(dbSheet); var data = dbSheet.getDataRange().getValues();
      var debriefData = {};
      for (var i = data.length - 1; i >= 1; i--) {
        if (safeGet(data[i], hm, '要請番号') === parsedPayload.id) {
          debriefData = { title: safeGet(data[i], hm, 'タイトル'), actualDiff: safeGet(data[i], hm, '想定との相違点'), gapBad: safeGet(data[i], hm, 'ギャップ課題'), gapGood: safeGet(data[i], hm, 'ギャップ良かった点'), gapMaster: safeGet(data[i], hm, 'マスタ改修提案'), team: safeGet(data[i], hm, 'チーム連携評価'), action: safeGet(data[i], hm, '次回アクションプラン'), dDate: formatDateForInput(safeGet(data[i], hm, '開催日')), dTime: formatTimeForInput(safeGet(data[i], hm, '開始時間')), dEndTime: formatTimeForInput(safeGet(data[i], hm, '終了時間')), dDuration: safeGet(data[i], hm, '所要時間'), dPlace: safeGet(data[i], hm, '場所'), timeline: safeGet(data[i], hm, 'タイムラインJSON'), status: safeGet(data[i], hm, 'ステータス'), summary: safeGet(data[i], hm, '事案概要'), patientInfo: safeGet(data[i], hm, '患者情報'), recorder: safeGet(data[i], hm, '記録者'), actualStaffs: safeGet(data[i], hm, '実際の対応スタッフ'), debriefStaffs: safeGet(data[i], hm, '参加スタッフ') }; break;
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ status: "success", debriefData: debriefData })).setMimeType(ContentService.MimeType.JSON);
    }

    // 6. デブリーフィング保存
    if (parsedPayload.action === "submit_debrief") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      var dbSheet = ss.getSheetByName('振り返りアーカイブ');
      if (!dbSheet) throw new Error("振り返りアーカイブが見つかりません");
      ensureColumn(dbSheet, 'タイトル');
      var hm = getHeaderMap(dbSheet); var p = parsedPayload.payload || {};
      var data = dbSheet.getDataRange().getValues(); var targetRow = -1;
      for (var i = 1; i < data.length; i++) { if (safeGet(data[i], hm, '要請番号') === p.id) { targetRow = i + 1; break; } }
      var existingRow = (targetRow > -1) ? data[targetRow - 1] : null;

      // 画面側で復元漏れ等により項目が空のまま送信された場合でも、
      // 既存の保存済み内容を空欄で上書きして消してしまわないよう、
      // 送信値が空の項目はスプレッドシート上の既存値を維持する。
      // （タイムスタンプ・要請番号・ステータスは常に今回の送信値で確定させる）
      function keepIfEmpty(newVal, colName) {
        if (newVal !== '' && newVal !== undefined && newVal !== null) return newVal;
        if (existingRow) { var old = safeGet(existingRow, hm, colName); if (old) return old; }
        return '';
      }
      var timelineJson = (p.timeline && p.timeline.length > 0)
        ? JSON.stringify(p.timeline)
        : keepIfEmpty('', 'タイムラインJSON');

      // 症例評価A〜F・初回バイタル・初回血液検査の各列は、以前から
      // シートに用意されていたが、これまでコードから一切書き込まれて
      // いなかった（未使用の空列）。タイムラインJSONの中に同じ情報が
      // 既にあるため、スプレッドシート単体でも読みやすく・一括処理
      // しやすいよう、保存のたびにここから要約して書き込む。
      var summaryFields = extractDebriefSummaryFields(p.timeline || []);

      var dataDict = {
        'タイムスタンプ': Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss"),
        '要請番号': p.id || '',
        // タイトルは画面で空欄に消すこともできるよう、送信されていれば空でもそのまま保存する
        // （古い画面からの送信でtitle自体が無い場合のみ既存値を維持）
        'タイトル': (p.title !== undefined && p.title !== null) ? String(p.title).trim() : keepIfEmpty('', 'タイトル'),
        '発生日': keepIfEmpty(p.date || '', '発生日'),
        '患者情報': keepIfEmpty(p.patientInfo || '', '患者情報'),
        '参加スタッフ': keepIfEmpty(p.debriefStaffs || '', '参加スタッフ'),
        '事案概要': keepIfEmpty(p.summary || '', '事案概要'),
        'タイムラインJSON': timelineJson,
        '記録者': keepIfEmpty(p.recorder || '', '記録者'),
        '実際の対応スタッフ': keepIfEmpty(p.actualStaffs || '', '実際の対応スタッフ'),
        '想定との相違点': keepIfEmpty(p.actualDiff || '', '想定との相違点'),
        'ギャップ課題': keepIfEmpty(p.gapBad || '', 'ギャップ課題'),
        'ギャップ良かった点': keepIfEmpty(p.gapGood || '', 'ギャップ良かった点'),
        'チーム連携評価': keepIfEmpty(p.team || '', 'チーム連携評価'),
        'マスタ改修提案': keepIfEmpty(p.gapMaster || '', 'マスタ改修提案'),
        '次回アクションプラン': keepIfEmpty(p.action || '', '次回アクションプラン'),
        '開催日': keepIfEmpty(p.dDate || '', '開催日'),
        '開始時間': keepIfEmpty(p.dTime || '', '開始時間'),
        '終了時間': keepIfEmpty(p.dEndTime || '', '終了時間'),
        '所要時間': keepIfEmpty(p.dDuration || '', '所要時間'),
        '場所': keepIfEmpty(p.dPlace || '', '場所'),
        'ステータス': p.status || '',
        '症例評価A': keepIfEmpty(summaryFields.evalA, '症例評価A'),
        '症例評価B': keepIfEmpty(summaryFields.evalB, '症例評価B'),
        '症例評価C': keepIfEmpty(summaryFields.evalC, '症例評価C'),
        '症例評価D': keepIfEmpty(summaryFields.evalD, '症例評価D'),
        '症例評価E': keepIfEmpty(summaryFields.evalE, '症例評価E'),
        '症例評価F': keepIfEmpty(summaryFields.evalF, '症例評価F'),
        '初回_HR': keepIfEmpty(summaryFields.hr, '初回_HR'),
        '初回_SpO2': keepIfEmpty(summaryFields.spo2, '初回_SpO2'),
        '初回_RR': keepIfEmpty(summaryFields.rr, '初回_RR'),
        '初回_BP収縮': keepIfEmpty(summaryFields.bpSys, '初回_BP収縮'),
        '初回_BP拡張': keepIfEmpty(summaryFields.bpDia, '初回_BP拡張'),
        '初回_BT': keepIfEmpty(summaryFields.bt, '初回_BT'),
        '初回_意識レベル': keepIfEmpty(summaryFields.loc, '初回_意識レベル'),
        '初回_PEWS': keepIfEmpty(summaryFields.pews, '初回_PEWS'),
        '初回_pH': keepIfEmpty(summaryFields.ph, '初回_pH'),
        '初回_pCO2': keepIfEmpty(summaryFields.pco2, '初回_pCO2'),
        '初回_pO2': keepIfEmpty(summaryFields.po2, '初回_pO2'),
        '初回_HCO3': keepIfEmpty(summaryFields.hco3, '初回_HCO3'),
        '初回_BE': keepIfEmpty(summaryFields.be, '初回_BE'),
        '初回_Lac': keepIfEmpty(summaryFields.lac, '初回_Lac'),
        '初回_WBC': keepIfEmpty(summaryFields.wbc, '初回_WBC'),
        '初回_Hb': keepIfEmpty(summaryFields.hb, '初回_Hb'),
        '初回_Plt': keepIfEmpty(summaryFields.plt, '初回_Plt'),
        '初回_CRP': keepIfEmpty(summaryFields.crp, '初回_CRP')
      };
      var newRow = createRowData(hm, dataDict);
      if (targetRow > -1) dbSheet.getRange(targetRow, 1, 1, newRow.length).setValues([newRow]);
      else dbSheet.appendRow(newRow);

      // タイムラインJSON（1セルに全時点をまとめて格納）は、スプレッドシート単体では
      // ピボットやグラフ化ができず、内容を見るにもJSONを開く必要があった。
      // 「タイムライン明細」シートに1事案1時点1項目=1行の正規化した形でも
      // 保存しておくことで、スプレッドシート上でそのままフィルタ・ソート・
      // 折れ線グラフ化ができるようにする（症例評価A-F等の「初回値」列は
      // このシートさえあれば代替できるが、素早く一覧参照できる利点があるため
      // 両方残す）。
      if (p.timeline && p.timeline.length > 0) syncTimelineDetail(ss, p.id, p.timeline);

      return ContentService.createTextOutput(JSON.stringify({ status: "success" })).setMimeType(ContentService.MimeType.JSON);
    }

    // 7. AIカルテ解析
    if (parsedPayload.action === "analyze_karte") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      var apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
      if (!apiKey) throw new Error("APIキーが設定されていません。");
      var target = parsedPayload.target;
      // 振り返り内容のAI下書き要約：他のtargetと異なり画像OCRではなく、
      // 入力済みタイムライン・医学的評価から振り返り文章の下書きを生成する
      if (target === "debrief_summary") {
        var summaryPrompt = "あなたは小児救急のインシデントレビュー（デブリーフィング）を支援するアシスタントです。"
          + "以下のタイムライン記録と医学的評価（ABCDEFアプローチ）をもとに、振り返りシートの「詳細分析・チーム連携評価」欄にそのまま使える"
          + "日本語の下書き文章を200〜350字程度で作成してください。事実に基づいて淡々と記述し、断定的な医学的判断や責任追及の表現は避け、"
          + "良かった点と気付いた点（改善余地）をバランス良く含めてください。マークダウン不可。出力は次のJSON形式のみ: {\"summary\": \"...\"}\n\n"
          + "【タイムライン】\n" + JSON.stringify(parsedPayload.timeline || []) + "\n\n"
          + "【医学的評価(ABCDEF)】\n" + JSON.stringify(parsedPayload.evalBlocks || []);
        // Gemini側が「高負荷」で一時的に失敗することがあり(This model is
        // currently experiencing high demand...)、その場合は少し待って
        // 再試行すれば通ることが多いため、最大2回まで自動リトライする。
        var summaryJson = null; var summaryLastErr = null;
        for (var attempt = 1; attempt <= 2; attempt++) {
          var summaryRes = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=" + apiKey, {
            method: "post", contentType: "application/json", muteHttpExceptions: true,
            payload: JSON.stringify({ contents: [{ parts: [{ text: summaryPrompt }] }], generationConfig: { temperature: 0.3, responseMimeType: "application/json" } })
          });
          summaryJson = JSON.parse(summaryRes.getContentText());
          if (!summaryJson.error) { summaryLastErr = null; break; }
          summaryLastErr = summaryJson.error;
          if (attempt < 2 && /high demand|overloaded|503/i.test(summaryLastErr.message || '')) { Utilities.sleep(2000); continue; }
          break;
        }
        if (summaryLastErr) throw new Error(summaryLastErr.message);
        var summaryClean = summaryJson.candidates[0].content.parts[0].text;
        var summaryMatch = summaryClean.match(/\{[\s\S]*\}/);
        if (summaryMatch) summaryClean = summaryMatch[0];
        return ContentService.createTextOutput(JSON.stringify({ status: "success", target: target, data: JSON.parse(summaryClean) })).setMimeType(ContentService.MimeType.JSON);
      }

      var promptText = "あなたは医療記録アシスタントです。提供されたデータから指定JSONのみ出力。マークダウン不可。読み取れない項目はキー自体を省略してください。数値以外の文字（単位・記号）は含めないでください。\n";
      if (target === "timeline") {
        promptText += "【抽出】時間(time)と内容(contentText)の配列。catは'処置','薬剤','記事'。例:[{\"time\":\"14:23\",\"cat\":\"記事\",\"contentText\":\"挿管\"}]";
      } else if (target === "vital") {
        promptText += "【抽出】バイタルサインを次のキーちょうどで出力してください: v_hr(心拍数/HR), v_spo2(SpO2%), v_rr(呼吸数/RR), v_bps(収縮期血圧), v_bpd(拡張期血圧), v_bt(体温)。例:{\"v_hr\":120,\"v_spo2\":98}";
      } else if (target === "blood") {
        var knownNames = getBloodTestNames(ss);
        promptText += "【抽出】この検体検査結果の画像・テキストから、数値が読み取れた項目だけを"
          + "次の候補リストの表記に厳密に一致させて出力してください（候補にない項目は無視）: "
          + knownNames.join('、') + "。\n出力形式は {\"項目名\": 数値, ...} 。項目名は必ず候補リストの文字列をそのまま使うこと。";
      } else {
        promptText += "【抽出】" + target + "に関する数値をJSON形式で出力。";
      }

      var parts = [{ text: promptText }];
      if (parsedPayload.imageText) parts.push({ text: "【テキスト】\n" + parsedPayload.imageText });
      if (parsedPayload.imageBase64) parts.push({ inlineData: { mimeType: parsedPayload.mimeType || "image/jpeg", data: parsedPayload.imageBase64.replace(/^data:image\/[a-z]+;base64,/, "") } });

      var res = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent?key=" + apiKey, {
        method: "post", contentType: "application/json", muteHttpExceptions: true, payload: JSON.stringify({ contents: [{ parts: parts }], generationConfig: { temperature: 0.0, responseMimeType: "application/json" } })
      });
      var json = JSON.parse(res.getContentText()); if (json.error) throw new Error(json.error.message);
      var cleanText = json.candidates[0].content.parts[0].text;
      var jsonMatch = cleanText.match(/\{[\s\S]*\}|\[[\s\S]*\]/);
      if (jsonMatch) cleanText = jsonMatch[0];
      return ContentService.createTextOutput(JSON.stringify({ status: "success", target: target, data: JSON.parse(cleanText) })).setMimeType(ContentService.MimeType.JSON);
    }

    // 9. ダッシュボード用集計データ（事案・振り返りの軽量一覧）
    if (parsedPayload.action === "fetch_dashboard") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      return ContentService.createTextOutput(JSON.stringify({ status: "success", data: getDashboardData(ss) })).setMimeType(ContentService.MimeType.JSON);
    }

    // 9. 使った人からのエラー・質問・要望・感想（ポケット支援ツール・スコアツールのフォーム）
    if (parsedPayload.action === "submit_feedback") {
      return ContentService.createTextOutput(JSON.stringify(submitFeedback(ss, parsedPayload))).setMimeType(ContentService.MimeType.JSON);
    }

    // 13. アカウント（シート「アカウント」とGASで管理。パスワードはソルト＋ペッパー＋繰り返しハッシュ）
    if (/^auth_/.test(String(parsedPayload.action || '')) && parsedPayload.action !== 'auth_config') {
      return jsonOut_(handleAuthAction_(ss, parsedPayload));
    }

    // 10. ログイン中のアカウントの確認（画面の表示用）
    if (parsedPayload.action === "whoami") {
      if (!authEnabled_()) return jsonOut_({ status: "success", authEnabled: false });
      var meAcc = verifyAccount_(parsedPayload.idToken);
      if (!meAcc) return jsonOut_({ status: "success", authEnabled: true, loggedIn: false });
      return jsonOut_({ status: "success", authEnabled: true, loggedIn: true, email: meAcc.email, emailVerified: meAcc.emailVerified, role: accountRole_(ss, meAcc.email) || '一般' });
    }

    // 12. 画面に Firebase のウェブAPIキー（公開されてよい値）を渡す。キーをリポジトリに書かないため（Firebaseに切り替えたとき用）
    if (parsedPayload.action === "auth_config") {
      return jsonOut_({ status: "success", apiKey: PropertiesService.getScriptProperties().getProperty('FIREBASE_API_KEY') || '', accountMail: accountMailOn_(), reviewLogin: reviewLoginOn_() });
    }

    // 11. お気に入り・メモの同期（ポケット支援ツール）
    if (parsedPayload.action === "sync_user_data") {
      return jsonOut_(syncUserData_(ss, parsedPayload));
    }

    // 15. アカウントの管理（accounts.html）。上位管理者だけ
    if (parsedPayload.action === "acc_list") return jsonOut_(accAdminList_(ss, parsedPayload));
    if (parsedPayload.action === "acc_update") return jsonOut_(accAdminUpdate_(ss, parsedPayload));

    // 14. マスタの編集（master.html）。ログイン＋「アカウント権限」で 管理者 以上の人だけ
    if (parsedPayload.action === "master_fetch") return jsonOut_(masterFetch_(ss, parsedPayload));
    if (parsedPayload.action === "master_save") return jsonOut_(masterSave_(ss, parsedPayload));
    if (parsedPayload.action === "master_history") return jsonOut_(masterHistory_(ss, parsedPayload));
    if (parsedPayload.action === "master_confirm") return jsonOut_(masterConfirm_(ss, parsedPayload));
    if (parsedPayload.action === "item_post") return jsonOut_(itemPost_(ss, parsedPayload));
    if (parsedPayload.action === "post_list") return jsonOut_(postList_(ss, parsedPayload));
    if (parsedPayload.action === "post_update") return jsonOut_(postUpdate_(ss, parsedPayload));

    // 8. ポータル情報取得（お知らせ・マニュアル・未完了アラート）
    if (parsedPayload.action === "fetch_portal_data") {
      var rg = reviewGate_(ss, parsedPayload); if (rg) return jsonOut_(rg);
      return ContentService.createTextOutput(JSON.stringify({ status: "success", data: getPortalData(ss) })).setMimeType(ContentService.MimeType.JSON);
    }

  } catch (err) {
    sendAdminEmail("doPost内処理エラー", err.toString() + "\n" + err.stack);
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

// AI画像解析（血液検査OCR）が結果を照合できるよう、マスタ＿検査シートから
// 血液カテゴリの項目名一覧だけを軽量に取得する
function getBloodTestNames(ss) {
  var names = [];
  var sheetTest = ss.getSheetByName('マスタ＿検査');
  if (!sheetTest) return names;
  var tData = sheetTest.getDataRange().getValues();
  var hMapTest = {}; var dataStartRow = 1;
  for (var i = 0; i < tData.length; i++) {
    if (tData[i].indexOf('大項目') !== -1 || tData[i].indexOf('検査項目名') !== -1) {
      for (var c = 0; c < tData[i].length; c++) { if (tData[i][c]) hMapTest[String(tData[i][c]).trim()] = c; }
      dataStartRow = i + 1; break;
    }
  }
  for (var i = dataStartRow; i < tData.length; i++) {
    var r = tData[i];
    var name = safeGet(r, hMapTest, '検査項目名');
    var category = safeGet(r, hMapTest, '大項目');
    // デブリーフィング側の検査値入力パネルは血液以外（尿・髄液・培養等）も
    // 対象にしたため、OCR照合候補も同じ範囲に合わせる
    if (name && (category === '血液' || category === '尿' || category === '髄液' || category === 'その他')) names.push(String(name).trim());
  }
  return names;
}

// ----------------------------------------------------
// 【ポータル用データ取得】お知らせ・マニュアル・未完了アラート
// ----------------------------------------------------
function getPortalData(ss) {
  var result = { news: [], manual: [], alerts: [] };

  // お知らせ: 日付, 区分, タイトル, 本文, ステータス（「公開」のみ返却・新しい順に最大10件）
  var newsSheet = ensureSheetWithHeaders(ss, 'お知らせ', ['日付', '区分', 'タイトル', '本文', 'ステータス']);
  var hmNews = getHeaderMap(newsSheet);
  var newsVals = newsSheet.getDataRange().getValues();
  for (var i = 1; i < newsVals.length; i++) {
    var r = newsVals[i];
    var title = safeGet(r, hmNews, 'タイトル');
    if (!title) continue;
    var status = String(safeGet(r, hmNews, 'ステータス')).trim();
    if (status && status !== '公開') continue;
    result.news.push({
      date: formatDateVal(safeGet(r, hmNews, '日付')),
      category: safeGet(r, hmNews, '区分'),
      title: title,
      content: safeGet(r, hmNews, '本文')
    });
  }
  result.news.sort(function (a, b) { return String(b.date).localeCompare(String(a.date)); });
  result.news = result.news.slice(0, 10);

  // マニュアル: 区分, タイトル, 本文
  var manualSheet = ensureSheetWithHeaders(ss, 'マニュアル', ['区分', 'タイトル', '本文']);
  var hmManual = getHeaderMap(manualSheet);
  var manualVals = manualSheet.getDataRange().getValues();
  for (var i = 1; i < manualVals.length; i++) {
    var r = manualVals[i];
    var mTitle = safeGet(r, hmManual, 'タイトル');
    if (!mTitle) continue;
    result.manual.push({
      category: safeGet(r, hmManual, '区分'),
      title: mTitle,
      content: safeGet(r, hmManual, '本文')
    });
  }

  // 未完了アラート: 事案アーカイブ にあって 振り返りアーカイブ が「完了」でない事案（直近60日・最大5件）
  try {
    var caseSheet = ss.getSheetByName('事案アーカイブ');
    var debriefSheet = ss.getSheetByName('振り返りアーカイブ');
    if (caseSheet && debriefSheet) {
      var hmCase = getHeaderMap(caseSheet);
      var hmDebrief = getHeaderMap(debriefSheet);
      var debriefVals = debriefSheet.getDataRange().getValues();
      var completedIds = {};
      var debriefTitles = {};
      for (var i = 1; i < debriefVals.length; i++) {
        var dRow = debriefVals[i];
        var dId = safeGet(dRow, hmDebrief, '要請番号');
        var dStatus = String(safeGet(dRow, hmDebrief, 'ステータス')).trim();
        if (dId && dStatus === '完了') completedIds[dId] = true;
        var dTitle = String(safeGet(dRow, hmDebrief, 'タイトル')).trim();
        if (dId && dTitle) debriefTitles[dId] = dTitle;
      }

      var caseVals = caseSheet.getDataRange().getValues();
      var now = new Date();
      var cutoff = new Date(now.getTime() - 60 * 24 * 60 * 60 * 1000);
      var pending = [];
      for (var i = caseVals.length - 1; i >= 1; i--) {
        var cRow = caseVals[i];
        var cId = safeGet(cRow, hmCase, '要請番号');
        if (!cId || completedIds[cId]) continue;
        if (String(safeGet(cRow, hmCase, '削除日時')).trim()) continue;
        var savedAtRaw = safeGet(cRow, hmCase, '保存日時');
        var savedAt = savedAtRaw ? new Date(String(savedAtRaw).replace(/\//g, '-')) : null;
        if (savedAt && !isNaN(savedAt.getTime()) && savedAt < cutoff) continue;
        var keywords = safeGet(cRow, hmCase, 'キーワード');
        var summary = safeGet(cRow, hmCase, '概要・経過');
        var label = debriefTitles[cId] || keywords || (summary ? String(summary).slice(0, 20) : cId);
        pending.push({ id: cId, label: label, date: safeGet(cRow, hmCase, '搬入日') });
        if (pending.length >= 5) break;
      }
      pending.forEach(function (p) {
        result.alerts.push({ id: p.id, message: "「" + p.label + "」事案の振り返りシートが未入力です。", link: "debriefing.html?id=" + encodeURIComponent(p.id) });
      });
    }
  } catch (e) {
    Logger.log("未完了アラート集計エラー: " + e.toString());
  }

  return result;
}

// ----------------------------------------------------
// 【全マスタ完全統合取得ロジック】
// ----------------------------------------------------
// ----------------------------------------------------
// 【成人データ（ポケット支援ツール用・別スプレッドシート）】
// 小児マスタとは別管理。読めなくても小児側は動くよう、失敗時は空配列を返す。
// ----------------------------------------------------
var ADULT_SHEET_ID = '1eMTyV7zb_6wcegCERmbLHfaXzBL32zNQyEIEO2J48EY';
function getAdultData() {
  var out = [];
  try {
    var sh = SpreadsheetApp.openById(ADULT_SHEET_ID).getSheetByName('成人データ');
    if (!sh) return out;
    var hm = getHeaderMap(sh); var vals = sh.getDataRange().getValues();
    adultSnapCheck_(vals, {});
    for (var i = 1; i < vals.length; i++) {
      var r = vals[i]; var name = String(safeGet(r, hm, '表示名')).trim();
      if (!name || masterOff_(r, hm)) continue;
      var kind = String(safeGet(r, hm, '種別')).trim();
      var pd = parseFloat(safeGet(r, hm, '製品用量')) || 0; var pu = String(safeGet(r, hm, '製品単位')).trim();
      var steps = []; for (var j = 1; j <= 10; j++) { var sv = safeGet(r, hm, 'Step' + j); if (sv !== '' && !isNaN(parseFloat(sv))) steps.push(parseFloat(sv)); }
      var flags = readStockFlags(r, hm);
      var mx = parseFloat(safeGet(r, hm, '最大投与量(上限)'));
      out.push({
        mode: String(safeGet(r, hm, 'モード')).trim() || '成人', category: String(safeGet(r, hm, 'カテゴリ')).trim(), kind: kind,
        type: kind, btnName: name, name: String(safeGet(r, hm, '商品名(代表)')).trim() || name, generic: String(safeGet(r, hm, '一般名')).trim(),
        comp: String(safeGet(r, hm, '組成・希釈')).trim(), stdDose: parseFloat(safeGet(r, hm, '標準投与量')) || 0, unit: String(safeGet(r, hm, '投与量単位')).trim(),
        spec: pd ? (pd + pu) : '', concMg: kind === '持続薬' ? pd : pd * (pu.toLowerCase() === 'g' ? 1000 : 1), amountUnit: kind === '持続薬' ? pu : '',
        concVol: parseFloat(safeGet(r, hm, '製品容量(mL)')) || 0, maxDose: isNaN(mx) ? 9999 : mx, steps: steps,
        minW: parseFloat(safeGet(r, hm, '対象体重_下限(kg)')) || 0, maxW: parseFloat(safeGet(r, hm, '対象体重_上限(kg)')) || 9999,
        size: String(safeGet(r, hm, 'サイズ・規格')).trim(),
        items: String(safeGet(r, hm, '含まれる項目名(セット用・読点区切り)')).split(/[、,]/).map(function (s) { return s.trim(); }).filter(String),
        note: String(safeGet(r, hm, '備考')).trim(), source: String(safeGet(r, hm, '出典')).trim(), refs: readDrugRefs(r, hm), row: i + 1, approved: flags.approved, stocked: flags.stocked
      });
      mTagChg_(out[out.length - 1], 'A', r, hm);
              mTagPosts_(out[out.length - 1], 'A');
    }
  } catch (e) { /* 成人データが読めなくても小児の動作は止めない */ }
  return out;
}

// 【薬剤の根拠参照】YJコード/添付文書URL/根拠資料ID(KCH資料アーカイブのID、読点区切り)。すべて空なら null
function readDrugRefs(r, hm) {
  var yj = String(safeGet(r, hm, 'YJコード')).trim(), pi = String(safeGet(r, hm, '添付文書URL')).trim();
  var ids = String(safeGet(r, hm, '根拠資料ID')).split(/[、,，\s]+/).map(function (x) { return x.trim(); }).filter(String);
  return (yj || pi || ids.length) ? { yj: yj, pi: pi, ids: ids } : null;
}

// 【資料アーカイブ（ポケット支援ツール用）】ヘリアプリと共通の「KCH資料アーカイブ」を直接読む（管理は1か所）。
// ログイン不要で配信するため「ポケット公開(◯)」列に◯がある行だけ、かつ非公開/要確認は除外して返す
var LIBRARY_SHEET_ID = '17ejBS_Uq6cWxkagnFQknfycbMGnoaV2q7234U5Pwqnc';
function getLibraryData() {
  var out = [];
  try {
    var sh = SpreadsheetApp.openById(LIBRARY_SHEET_ID).getSheetByName('資料データベース');
    if (!sh) return out;
    var vals = sh.getDataRange().getDisplayValues(); if (vals.length < 2) return out;
    var hm = {}; vals[0].forEach(function (h, i) { hm[String(h).trim()] = i; });
    for (var i = 1; i < vals.length; i++) {
      var r = vals[i]; var title = String(safeGet(r, hm, '資料名')).trim(); if (!title) continue;
      var pub = String(safeGet(r, hm, 'ポケット公開(◯)')).trim(); if (['◯', '○', '〇', 'O', 'o'].indexOf(pub) === -1) continue;
      var st = String(safeGet(r, hm, '公開ステータス')).trim() || '共有中';
      if (st === '非公開' || st === '要確認') continue;
      out.push({ id: String(safeGet(r, hm, 'ID')).trim(), row: i + 1, title: title, url: String(safeGet(r, hm, 'ドライブURL')).trim(), large: String(safeGet(r, hm, '【種類】（大分類）')).trim() || '未分類',
        medium: String(safeGet(r, hm, '【対象領域】（中分類）')).trim() || '全般', tags: String(safeGet(r, hm, '検索用キーワード（タグ）')).split(/[,，、\s]+/).filter(String),
        desc: String(safeGet(r, hm, '概要・特記事項')).trim(), date: String(safeGet(r, hm, '更新日')).trim(), target: String(safeGet(r, hm, '対象(小児/成人/共通)')).trim() || '共通' });
    }
  } catch (e) { }
  return out;
}

function getMasterData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("スプレッドシートに接続できません。");
  var data = {
    drugs: [], equipment: [], scenarios: [], staff: [], weightMaster: [], pewsMaster: [], treatments: [],
    keywords: [], hospitals: {}, emsList: {}, ventilators: [], settings: {}, tests: []
  };

  try {
    // 1. マスタ管理シート (全角/半角自動判定)
    var sheetAdmin = ss.getSheetByName('マスタ＿管理') || ss.getSheetByName('マスタ_管理');
    if (sheetAdmin) {
      var adminData = sheetAdmin.getDataRange().getValues();
      for (var i = 1; i < adminData.length; i++) {
        var r = adminData[i];
        if (r.length > 1 && r[1] != null && r[1] !== "") { var kw = String(r[1]).trim(); if (kw !== "") data.keywords.push(kw); }
        if (r.length > 3 && r[2] != null && r[3] != null) {
          var hCat = String(r[2]).trim(); var hName = String(r[3]).trim();
          if (hCat !== "" && hName !== "") { if (!data.hospitals[hCat]) data.hospitals[hCat] = []; data.hospitals[hCat].push(hName); }
        }
        if (r.length > 5 && r[4] != null && r[5] != null) {
          var eReg = String(r[4]).trim(); var eName = String(r[5]).trim();
          if (eReg !== "" && eName !== "") { if (!data.emsList[eReg]) data.emsList[eReg] = []; data.emsList[eReg].push(eName); }
        }
      }
    }

    // 1b. 人工呼吸器マスタ（旧: マスタ＿管理に同居していたものを独立シート化）
    var sheetVent = ss.getSheetByName('マスタ＿人工呼吸器');
    if (sheetVent) {
      var hmV = getHeaderMap(sheetVent); var vVals = sheetVent.getDataRange().getValues();
      for (var i = 1; i < vVals.length; i++) {
        var r = vVals[i]; if (!r || r.length < 2 || masterOff_(r, hmV)) continue;
        var maker = String(safeGet(r, hmV, 'メーカー')).trim(); var model = String(safeGet(r, hmV, '機種')).trim();
        if (maker !== "" && model !== "") {
          data.ventilators.push({ maker: maker, model: model, minW: parseFloat(safeGet(r, hmV, '対象体重_下限(kg)')) || 0, maxW: parseFloat(safeGet(r, hmV, '対象体重_上限(kg)')) || 999, desc: String(safeGet(r, hmV, '説明')).trim() });
        }
      }
    }

    // 1c. 各種計算設定マスタ（旧: マスタ＿管理に同居していたものを独立シート化）
    var sheetCfg = ss.getSheetByName('マスタ＿設定');
    if (sheetCfg) {
      var hmCfg = getHeaderMap(sheetCfg); var cfgVals = sheetCfg.getDataRange().getValues();
      for (var i = 1; i < cfgVals.length; i++) {
        var r = cfgVals[i]; if (!r || r.length < 2) continue;
        var sKey = String(safeGet(r, hmCfg, '設定キー')).trim();
        var sVal = safeGet(r, hmCfg, '値');
        if (sKey !== "" && sVal !== "") data.settings[sKey] = isNaN(parseFloat(sVal)) ? sVal : parseFloat(sVal);
      }
    }

    // デフォルト補定
    if (Object.keys(data.settings).length === 0) {
      data.settings = { Defib_First_J_per_kg: 2, Defib_Second_J_per_kg: 4, Defib_Max_J: 200, Defib_Pad_Adult_Weight: 10, Defib_Steps: "10,15,20,30,50,70,100,150,200", Tube_Depth_Age_Coef: 0.5, Tube_Depth_Age_Base: 12, Tube_Depth_Wt_Coef: 0.5, Tube_Depth_Wt_Base: 8, Adrenaline_Dose_per_kg: 0.01, Adrenaline_Max_Dose: 10 };
    }

    // 2. スタッフマスタ
    var sheetStaff = ss.getSheetByName('マスタ＿スタッフ') || ss.getSheetByName('マスタースタッフ') || ss.getSheetByName('マスタ_スタッフ');
    if (sheetStaff) {
      var hmSt = getHeaderMap(sheetStaff); var stVals = sheetStaff.getDataRange().getValues();
      for (var i = 1; i < stVals.length; i++) {
        var r = stVals[i]; if (!r || r.length < 3 || masterOff_(r, hmSt)) continue;
        if (hmSt.hasOwnProperty('フルネーム(選択用)') && r[hmSt['フルネーム(選択用)']]) {
          data.staff.push({ displayName: String(safeGet(r, hmSt, 'フルネーム(選択用)')).trim(), lastName: String(safeGet(r, hmSt, '姓')).trim(), dept: String(safeGet(r, hmSt, '所属')), roleType: String(safeGet(r, hmSt, '職種')).trim(), phone: hmSt.hasOwnProperty('番号') ? String(safeGet(r, hmSt, '番号')).trim() : "" });
        }
      }
    }

    // 3. 薬品単発
    var sheetSingle = ss.getSheetByName('マスタ＿薬品単発');
    if (sheetSingle) {
      var hm = getHeaderMap(sheetSingle); var vals = sheetSingle.getDataRange().getValues();
      for (var i = 1; i < vals.length; i++) {
        var r = vals[i]; if (!r || r.length < 5 || masterOff_(r, hm)) continue;
        if (hm.hasOwnProperty('商品名(代表)') && r[hm['商品名(代表)']]) {
          var productDose = (parseFloat(safeGet(r, hm, '製品用量')) || 1) * (String(safeGet(r, hm, '製品単位')).trim().toLowerCase() === 'g' ? 1000 : 1);
          var flagsSingle = readStockFlags(r, hm);
          data.drugs.push({ type: "単発薬", category: String(safeGet(r, hm, '区分')), btnName: String(safeGet(r, hm, '表示名') || safeGet(r, hm, '商品名(代表)')).trim(), name: String(safeGet(r, hm, '商品名(代表)')).trim(), spec: safeGet(r, hm, '製品用量') + safeGet(r, hm, '製品単位'), comp: String(safeGet(r, hm, '組成・希釈方法')).trim(), stdDose: parseFloat(safeGet(r, hm, '標準投与量')) || 0, unit: String(safeGet(r, hm, '投与量単位')), concMg: productDose, concVol: parseFloat(safeGet(r, hm, '製品容量(mL)')) || 1, maxDose: parseFloat(safeGet(r, hm, '最大投与量(上限)')) || 9999, note: String(safeGet(r, hm, '備考')), basis: String(safeGet(r, hm, '用量の根拠区分')).trim(), basisNote: String(safeGet(r, hm, '根拠/出典')).trim(), refs: readDrugRefs(r, hm), row: i + 1, approved: flagsSingle.approved, stocked: flagsSingle.stocked });
          mTagChg_(data.drugs[data.drugs.length - 1], 'S', r, hm);
          mTagPosts_(data.drugs[data.drugs.length - 1], 'S');
        }
      }
    }

    // 4. 薬品持続
    var sheetCont = ss.getSheetByName('マスタ＿薬品持続');
    if (sheetCont) {
      var hmC = getHeaderMap(sheetCont); var valsC = sheetCont.getDataRange().getValues();
      for (var i = 1; i < valsC.length; i++) {
        var r = valsC[i]; if (!r || r.length < 5 || masterOff_(r, hmC)) continue;
        if (hmC.hasOwnProperty('商品名(代表)') && r[hmC['商品名(代表)']]) {
          var productDoseC = (parseFloat(safeGet(r, hmC, '原液薬量')) || 1) * (String(safeGet(r, hmC, '薬量単位')).trim().toLowerCase() === 'g' ? 1000 : 1);
          var steps = []; for (var j = 1; j <= 10; j++) { var stepKey = 'Step' + j; if (hmC.hasOwnProperty(stepKey) && r[hmC[stepKey]] !== "") steps.push(parseFloat(r[hmC[stepKey]])); }
          var flagsCont = readStockFlags(r, hmC);
          data.drugs.push({ type: "持続薬", category: String(safeGet(r, hmC, '区分')), btnName: String(safeGet(r, hmC, '表示名') || safeGet(r, hmC, '商品名(代表)')).trim(), name: String(safeGet(r, hmC, '商品名(代表)')).trim(), comp: String(safeGet(r, hmC, '組成・希釈（表示用）')).trim(), stdDose: 0, unit: String(safeGet(r, hmC, '処方単位') || 'γ'), concMg: productDoseC, concVol: parseFloat(safeGet(r, hmC, '総液量')) || 1, maxDose: 9999, note: String(safeGet(r, hmC, '備考')), basis: String(safeGet(r, hmC, '用量の根拠区分')).trim(), basisNote: String(safeGet(r, hmC, '根拠/出典')).trim(), steps: steps, refs: readDrugRefs(r, hmC), row: i + 1, approved: flagsCont.approved, stocked: flagsCont.stocked });
          mTagChg_(data.drugs[data.drugs.length - 1], 'C', r, hmC);
          mTagPosts_(data.drugs[data.drugs.length - 1], 'C');
        }
      }
    }

    // 5. 物品マスタ
    var sheetEq = ss.getSheetByName('マスタ＿物品');
    if (sheetEq) {
      var hmE = getHeaderMap(sheetEq); var eVals = sheetEq.getDataRange().getValues();
      for (var i = 1; i < eVals.length; i++) {
        var r = eVals[i]; if (!r || r.length < 3 || masterOff_(r, hmE)) continue;
        if (hmE.hasOwnProperty('大項目') && r[hmE['大項目']]) {
          // 対象身長・対象年齢はシート上には以前から用意されていたが、
          // これまでgetMasterData()側で読み込んでおらず未使用のまま放置されていた。
          // 体重は測定/推定値として最も信頼できる主指標のまま維持しつつ、
          // 身長・年齢は「体重で選んだサイズが年齢・身長的に妥当か」の
          // クロスチェック用の補助情報としてフロント側に渡す。
          var flagsEq = readStockFlags(r, hmE);
          data.equipment.push({ category: String(safeGet(r, hmE, '区分(ABCDE)')), name: String(safeGet(r, hmE, '大項目')).trim(), size: String(safeGet(r, hmE, 'サイズ・規格')) + (safeGet(r, hmE, '単位') ? ' ' + safeGet(r, hmE, '単位') : ''), minW: parseFloat(safeGet(r, hmE, '対象体重_下限(kg)')) || 0, maxW: parseFloat(safeGet(r, hmE, '対象体重_上限(kg)')) || 9999, minH: parseFloat(safeGet(r, hmE, '対象身長_下限(cm)')) || 0, maxH: parseFloat(safeGet(r, hmE, '対象身長_上限(cm)')) || 9999, minAge: parseFloat(safeGet(r, hmE, '対象年齢_下限(歳)')) || 0, maxAge: parseFloat(safeGet(r, hmE, '対象年齢_上限(歳)')) || 999, note: String(safeGet(r, hmE, '備考')), basis: String(safeGet(r, hmE, 'サイズの根拠区分')).trim(), basisNote: String(safeGet(r, hmE, '根拠/出典')).trim(), refs: readDrugRefs(r, hmE), row: i + 1, approved: flagsEq.approved, stocked: flagsEq.stocked });
          mTagChg_(data.equipment[data.equipment.length - 1], 'E', r, hmE);
          mTagPosts_(data.equipment[data.equipment.length - 1], 'E');
        }
      }
    }

    // 6. セット・シナリオマスタ
    var sheetSet = ss.getSheetByName('マスタ＿セット');
    if (sheetSet) {
      var hmS = getHeaderMap(sheetSet); var sVals = sheetSet.getDataRange().getValues();
      // このシートは項目数に上限を設けないため「含まれる項目名」という
      // 同名ヘッダーがD列以降に何十列も並ぶ構造になっている。
      // getHeaderMap()はヘッダー文字列をキーにした単純なマップなので、
      // 同名ヘッダーが複数あると後の列が前の列を上書きしてしまい、
      // hmS['含まれる項目名']は「最初の」列ではなく「最後の」列のインデックスに
      // なっていた。その結果ほぼ全ての行で実際の項目データより後ろから
      // 読み始めることになり、シナリオ/セットの紐づけ項目がほぼ空になっていた
      // （データ自体はシートに残っており消えていない）。
      // ヘッダー行を直接走査して最初の出現列を使うことで回避する。
      var headerRowSet = sVals[0] || [];
      var firstItemCol = -1;
      for (var hc = 0; hc < headerRowSet.length; hc++) { if (String(headerRowSet[hc]).trim() === '含まれる項目名') { firstItemCol = hc; break; } }
      for (var i = 1; i < sVals.length; i++) {
        var r = sVals[i]; if (!r || r.length < 2 || masterOff_(r, hmS)) continue;
        if (hmS.hasOwnProperty('セット名') && r[hmS['セット名']]) {
          var items = []; if (firstItemCol !== -1) { for (var j = firstItemCol; j < r.length; j++) { var hj = String(headerRowSet[j] == null ? '' : headerRowSet[j]).trim(); if (hj !== '' && hj !== '含まれる項目名') continue; if (r[j]) items.push(String(r[j]).trim()); } }
          data.scenarios.push({ name: String(r[hmS['セット名']]).trim(), type: String(safeGet(r, hmS, '区分')), items: items });
          mTagChg_(data.scenarios[data.scenarios.length - 1], 'SET', r, hmS);
          mTagPosts_(data.scenarios[data.scenarios.length - 1], 'SET');
        }
      }
    }

    // 7. 体格マスタ
    var sheetWeight = ss.getSheetByName('マスタ＿体格');
    if (sheetWeight) {
      var hmW = getHeaderMap(sheetWeight); var wtVals = sheetWeight.getDataRange().getValues();
      for (var i = 1; i < wtVals.length; i++) {
        var r = wtVals[i]; if (!r || r.length < 10) continue;
        if (hmW.hasOwnProperty('月齢') && r[hmW['月齢']] !== "") {
          data.weightMaster.push({ months: parseInt(safeGet(r, hmW, '月齢')) || 0, m_low: parseFloat(safeGet(r, hmW, '男子_体重3%')) || 0, m_mid: parseFloat(safeGet(r, hmW, '男子_体重50%')) || 0, m_high: parseFloat(safeGet(r, hmW, '男子_体重97%')) || 0, m_h_low: parseFloat(safeGet(r, hmW, '男子_身長3%（下限）')) || 0, m_h_mid: parseFloat(safeGet(r, hmW, '男子_身長50%')) || 0, m_h_high: parseFloat(safeGet(r, hmW, '男子_身長97%（上限）')) || 0, f_low: parseFloat(safeGet(r, hmW, '女子_体重3%')) || 0, f_mid: parseFloat(safeGet(r, hmW, '女子_体重50%')) || 0, f_high: parseFloat(safeGet(r, hmW, '女子_体重97%')) || 0, f_h_low: parseFloat(safeGet(r, hmW, '女子_身長3%（下限）')) || 0, f_h_mid: parseFloat(safeGet(r, hmW, '女子_身長50%')) || 0, f_h_high: parseFloat(safeGet(r, hmW, '女子_身長97%（上限）')) || 0 });
        }
      }
    }

    // 8. PEWS基準値マスタ
    var sheetPews = ss.getSheetByName('マスタ＿小児基準値');
    if (sheetPews) {
      var hmP = getHeaderMap(sheetPews); var pVals = sheetPews.getDataRange().getValues();
      for (var i = 1; i < pVals.length; i++) {
        var r = pVals[i]; if (!r || r.length < 5) continue;
        if (hmP.hasOwnProperty('判定項目') && r[hmP['判定項目']]) {
          data.pewsMaster.push({ item: String(safeGet(r, hmP, '判定項目')).trim(), ageMin: parseInt(safeGet(r, hmP, '年齢下限')) || 0, ageMax: parseInt(safeGet(r, hmP, '年齢上限')) || 99, normalMin: parseInt(safeGet(r, hmP, '正常値下限')) || 0, normalMax: parseInt(safeGet(r, hmP, '正常値上限')) || 999, th1: parseInt(safeGet(r, hmP, 'スコア1しきい値')) || 0, th2: parseInt(safeGet(r, hmP, 'スコア2しきい値')) || 999, th3: parseInt(safeGet(r, hmP, 'スコア3しきい値')) || 999 });
        }
      }
    }

    // 9. 処置マスタ
    var sheetTx = ss.getSheetByName('マスタ＿処置');
    if (sheetTx) {
      var hmTx = getHeaderMap(sheetTx); var txVals = sheetTx.getDataRange().getValues();
      var cKbn = ""; var cDai = ""; var cChu = "";
      for (var i = 1; i < txVals.length; i++) {
        var r = txVals[i]; if (!r || r.length === 0) continue;
        if (safeGet(r, hmTx, '区分') !== "") cKbn = String(safeGet(r, hmTx, '区分')).trim();
        if (safeGet(r, hmTx, '大項目') !== "") { cDai = String(safeGet(r, hmTx, '大項目')).trim(); cChu = ""; }
        if (safeGet(r, hmTx, '中項目') !== "") cChu = String(safeGet(r, hmTx, '中項目')).trim();
        var opt = hmTx.hasOwnProperty('選択肢') && r[hmTx['選択肢']] != null ? String(r[hmTx['選択肢']]).trim() : "";
        if (opt !== "") data.treatments.push({ category: cKbn, large: cDai, medium: cChu, name: opt, style: String(safeGet(r, hmTx, '方式')).trim() });
      }
    }

    // 10. 検査マスタ
    var sheetTest = ss.getSheetByName('マスタ＿検査');
    if (sheetTest) {
      var tData = sheetTest.getDataRange().getValues();
      var hMapTest = {}; var dataStartRow = 1;
      for (var i = 0; i < tData.length; i++) {
        if (tData[i].indexOf('大項目') !== -1 || tData[i].indexOf('検査項目名') !== -1) {
          for (var c = 0; c < tData[i].length; c++) { if (tData[i][c]) hMapTest[String(tData[i][c]).trim()] = c; }
          dataStartRow = i + 1; break;
        }
      }
      for (var i = dataStartRow; i < tData.length; i++) {
        var r = tData[i]; var name = safeGet(r, hMapTest, '検査項目名');
        if (name && !masterOff_(r, hMapTest)) {
          data.tests.push({ category: safeGet(r, hMapTest, '大項目'), subCategory: safeGet(r, hMapTest, '検体種別'), name: String(name).trim(), min: safeGet(r, hMapTest, '正常値下限'), max: safeGet(r, hMapTest, '正常値上限'), unit: safeGet(r, hMapTest, '単位'), note: safeGet(r, hMapTest, '備考') });
        }
      }
    }

  } catch (e) { throw new Error("マスタ一括読み込みエラー: " + e.toString()); }

  // 作戦盤・デブリーフィングが要求する全オブジェクトを絶対に漏らさず返却
  return {
    status: "success",
    gasVersion: GAS_VERSION,
    recentChanges: mRecent_().list,
    postsOpen: mPosts_().openTotal,
    masters: { staffList: data.staff, keywordList: data.keywords, hospitalList: data.hospitals, emsList: data.emsList },
    drugs: data.drugs,
    equipment: data.equipment,
    scenarios: data.scenarios,
    weightMaster: data.weightMaster,
    pewsMaster: data.pewsMaster,
    treatments: data.treatments,
    tests: data.tests,
    ventilators: data.ventilators,
    settings: data.settings,
    adult: getAdultData(),
    library: getLibraryData()
  };
}

// ダッシュボード（dashboard.html）用：事案アーカイブと振り返りアーカイブから
// グラフ化に必要な項目だけを軽量に返す（完全復元用JSON等の重い列は返さない）
function getDashboardData(ss) {
  var out = { cases: [], debriefs: [] };
  var caseSheet = ss.getSheetByName('事案アーカイブ');
  if (caseSheet) {
    var hm = getHeaderMap(caseSheet); var vals = caseSheet.getDataRange().getValues();
    for (var i = 1; i < vals.length; i++) {
      var r = vals[i]; var id = safeGet(r, hm, '要請番号'); if (!id) continue;
      out.cases.push({
        id: id, date: formatDateVal(safeGet(r, hm, '搬入日')), age: safeGet(r, hm, '年齢/月齢'), sex: safeGet(r, hm, '性別'),
        caseType: safeGet(r, hm, '事案種別'), facility: safeGet(r, hm, '紹介元医療機関'), keywords: safeGet(r, hm, 'キーワード'),
        staff: [safeGet(r, hm, '統括'), safeGet(r, hm, '気道管理'), safeGet(r, hm, '胸骨圧迫'), safeGet(r, hm, 'ルート・薬剤'), safeGet(r, hm, '記録')].join(',')
      });
    }
  }
  var dSheet = ss.getSheetByName('振り返りアーカイブ');
  if (dSheet) {
    var hmD = getHeaderMap(dSheet); var dv = dSheet.getDataRange().getValues();
    for (var j = 1; j < dv.length; j++) {
      var d = dv[j]; var did = safeGet(d, hmD, '要請番号'); if (!did) continue;
      var tl = []; try { var tj = safeGet(d, hmD, 'タイムラインJSON'); if (tj) tl = JSON.parse(tj); } catch (eTl) { tl = []; }
      var drugs = tl.filter(function (t) { return t && t.cat === '薬剤' && t.contentText; }).map(function (t) { return String(t.contentText).split(' ')[0]; });
      out.debriefs.push({
        id: did, title: safeGet(d, hmD, 'タイトル'), status: String(safeGet(d, hmD, 'ステータス')).trim(),
        dDate: formatDateVal(safeGet(d, hmD, '開催日')), occurDate: formatDateVal(safeGet(d, hmD, '発生日')), stamp: String(formatDateVal(safeGet(d, hmD, 'タイムスタンプ'))),
        duration: safeGet(d, hmD, '所要時間'), staffs: safeGet(d, hmD, '参加スタッフ'), timelineCount: tl.length, drugs: drugs.join(','),
        hasGood: !!safeGet(d, hmD, 'ギャップ良かった点'), hasBad: !!safeGet(d, hmD, 'ギャップ課題'), hasAction: !!safeGet(d, hmD, '次回アクションプラン'), hasMaster: !!safeGet(d, hmD, 'マスタ改修提案')
      });
    }
  }
  return out;
}

// ===== 使った人からのフィードバック（submit_feedback） =====
// 書き込み先: このスプレッドシートの「フィードバック」シート（無ければ作る）。読むときは「フィードバック集計」シート。
// 集計シートと入力規則・フィルタは setupFeedbackSheets() を一度エディタで実行して作る。
var FEEDBACK_SHEET = 'フィードバック';
var FEEDBACK_SUMMARY_SHEET = 'フィードバック集計';
var FEEDBACK_HEADERS = ['受付日時', '種別', 'ページ', 'タブ', '対象', 'モード', '内容', '体重(任意)', '状態', '対応メモ', '端末ID', '端末', 'アプリ版'];
var FEEDBACK_TYPES = ['エラー', '質問', '要望', '感想'];
var FEEDBACK_STATES = ['未対応', '対応中', '対応済み', '対応しない'];
var FEEDBACK_MAX_TEXT = 1000;
var FEEDBACK_MAIL_TYPES = ['エラー'];      // この種別はマスタ＿管理のアドレスにメールでも知らせる
var FEEDBACK_LIMIT_ALL = 40;               // 10分間に全体で受け付ける件数
var FEEDBACK_LIMIT_DEVICE = 5;             // 10分間に1台から受け付ける件数
var FEEDBACK_MAIL_PER_DAY = 20;

// セルに入れる文字列を整える（制御文字を除き、長さを切り、= + - @ で始まる値は数式にならないよう ' を付ける）
function fbClean(v, max) {
  var t = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim();
  if (t.length > max) t = t.slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

function fbDevice(ua) {
  ua = String(ua || '');
  var os = /iPhone/.test(ua) ? 'iPhone' : /iPad/.test(ua) ? 'iPad' : /Android/.test(ua) ? 'Android' : /Macintosh/.test(ua) ? 'Mac' : /Windows/.test(ua) ? 'Windows' : 'その他';
  var br = /Edg\//.test(ua) ? 'Edge' : /CriOS|Chrome\//.test(ua) ? 'Chrome' : /FxiOS|Firefox\//.test(ua) ? 'Firefox' : /Safari\//.test(ua) ? 'Safari' : '';
  return os + (br ? ' ' + br : '');
}

function ensureFeedbackSheet(ss) {
  var sh = ensureSheetWithHeaders(ss, FEEDBACK_SHEET, FEEDBACK_HEADERS);
  var hm = getHeaderMap(sh);
  FEEDBACK_HEADERS.forEach(function (h) { if (!hm.hasOwnProperty(h)) hm = ensureColumn(sh, h); });
  return { sheet: sh, hm: hm };
}

function submitFeedback(ss, p) {
  p = p || {};
  if (p.hp) return { status: 'success' };  // 人には見えない欄に入力がある＝機械的な投稿。保存せず成功扱い
  var text = fbClean(p.text, FEEDBACK_MAX_TEXT);
  if (!text) return { status: 'error', message: '内容が空です。' };
  var type = FEEDBACK_TYPES.indexOf(String(p.type)) >= 0 ? String(p.type) : 'その他';
  var cid = String(p.cid || '').slice(0, 40);
  var cidHash = cid ? Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, cid).slice(0, 4).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('') : '';

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { status: 'error', message: '混み合っています。少し待ってからもう一度お試しください。' };
  try {
    var cache = CacheService.getScriptCache();
    var nAll = Number(cache.get('fb_all') || 0);
    var nDev = cidHash ? Number(cache.get('fb_d_' + cidHash) || 0) : 0;
    if (nAll >= FEEDBACK_LIMIT_ALL || nDev >= FEEDBACK_LIMIT_DEVICE) return { status: 'error', message: '短い時間に送信が集中しています。しばらくしてからお試しください。' };
    cache.put('fb_all', String(nAll + 1), 600);
    if (cidHash) cache.put('fb_d_' + cidHash, String(nDev + 1), 600);

    var f = ensureFeedbackSheet(ss);
    var row = createRowData(f.hm, {
      '受付日時': new Date(),
      '種別': type,
      'ページ': fbClean(p.page, 40),
      'タブ': fbClean(p.tab, 100),
      '対象': fbClean(p.target, 100),
      'モード': fbClean(p.mode, 10),
      '内容': text,
      '体重(任意)': fbClean(p.weight, 40),
      '状態': '未対応',
      '端末ID': cidHash,
      '端末': fbDevice(p.ua),
      'アプリ版': fbClean(p.ver, 20)
    });
    f.sheet.appendRow(row);

    if (FEEDBACK_MAIL_TYPES.indexOf(type) >= 0) {
      var day = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
      var nMail = Number(cache.get('fb_mail_' + day) || 0);
      if (nMail < FEEDBACK_MAIL_PER_DAY) {
        cache.put('fb_mail_' + day, String(nMail + 1), 21600);
        sendAdminEmail('ポケット: ' + type + 'の投稿', [
          'ページ: ' + fbClean(p.page, 40) + ' / タブ: ' + fbClean(p.tab, 100) + ' / 対象: ' + fbClean(p.target, 100) + ' / モード: ' + fbClean(p.mode, 10),
          '', text, '', '「' + FEEDBACK_SHEET + '」シートに記録しました。'].join('\n'));
      }
    }
  } finally {
    lock.releaseLock();
  }
  return { status: 'success' };
}

// 一度だけエディタで実行: 「フィードバック」シートの整え（固定行・入力規則・フィルタ）と「フィードバック集計」シートの作成
function setupFeedbackSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var f = ensureFeedbackSheet(ss);
  var sh = f.sheet, hm = f.hm;
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#e3f2ea');
  var col = function (h) { return hm[h] + 1; };
  var maxR = Math.max(sh.getMaxRows() - 1, 1);
  sh.getRange(2, col('受付日時'), maxR, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  sh.getRange(2, col('種別'), maxR, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FEEDBACK_TYPES.concat(['その他']), true).setAllowInvalid(true).build());
  sh.getRange(2, col('状態'), maxR, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FEEDBACK_STATES, true).setAllowInvalid(false).build());
  sh.setColumnWidth(col('内容'), 360);
  sh.getRange(2, col('内容'), maxR, 1).setWrap(true);
  if (!sh.getFilter()) sh.getRange(1, 1, sh.getMaxRows(), sh.getLastColumn()).createFilter();

  var L = function (h) { var n = col(h), s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  var src = "'" + FEEDBACK_SHEET + "'!";
  var rng = function (h) { return src + L(h) + '2:' + L(h); };
  var sum = ss.getSheetByName(FEEDBACK_SUMMARY_SHEET) || ss.insertSheet(FEEDBACK_SUMMARY_SHEET);
  sum.clear();
  var rows = [['フィードバック集計（「' + FEEDBACK_SHEET + '」シートから自動計算。この表は書き換えないでください）', '', '', '', '', ''],
              ['種別', '合計'].concat(FEEDBACK_STATES)];
  FEEDBACK_TYPES.concat(['その他']).forEach(function (t, i) {
    var r = i + 3;
    var line = [t, '=COUNTIF(' + rng('種別') + ',A' + r + ')'];
    FEEDBACK_STATES.forEach(function (st, j) { line.push('=COUNTIFS(' + rng('種別') + ',$A' + r + ',' + rng('状態') + ',' + String.fromCharCode(67 + j) + '$2)'); });
    rows.push(line);
  });
  sum.getRange(1, 1, rows.length, 6).setValues(rows);
  sum.getRange(2, 1, 1, 6).setFontWeight('bold').setBackground('#e3f2ea');
  sum.getRange(1, 1).setFontWeight('bold');

  var q = function (title, where, at) {
    sum.getRange(at, 1).setValue(title + '（新しい順に25件まで。全部は「' + FEEDBACK_SHEET + '」シートのフィルタで）').setFontWeight('bold');
    var cols = [L('受付日時'), L('種別'), L('ページ'), L('タブ'), L('対象'), L('内容'), L('状態'), L('対応メモ')];
    sum.getRange(at + 1, 1).setFormula('=IFERROR(QUERY(' + src + 'A1:' + L('アプリ版') + ',"select ' + cols.join(',') + ' where ' + where + ' order by ' + L('受付日時') + ' desc limit 25",1),"（まだありません）")');
  };
  var start = rows.length + 2;
  sum.getRange(start, 1).setValue('未対応が多いページ・タブ（上位7）').setFontWeight('bold');
  sum.getRange(start + 1, 1).setFormula('=IFERROR(QUERY(' + src + 'A1:' + L('アプリ版') + ',"select ' + L('ページ') + ',' + L('タブ') + ',count(' + L('種別') + ') where ' + L('状態') + " = '未対応' group by " + L('ページ') + ',' + L('タブ') + ' order by count(' + L('種別') + ') desc limit 7",1),"（まだありません）")');
  q('🐞 未対応のエラー', L('種別') + " = 'エラー' and " + L('状態') + " = '未対応'", start + 10);
  q('❓ 未対応の質問', L('種別') + " = '質問' and " + L('状態') + " = '未対応'", start + 40);
  q('💡 要望', L('種別') + " = '要望'", start + 70);
  q('💬 感想', L('種別') + " = '感想'", start + 100);
  sum.getRange(9, 1, Math.max(sum.getMaxRows() - 8, 1), 1).setNumberFormat('yyyy/mm/dd hh:mm');  // 一覧の受付日時を日付で表示
  sum.setColumnWidth(6, 360);
  sum.setFrozenRows(2);
  return '「' + FEEDBACK_SHEET + '」と「' + FEEDBACK_SUMMARY_SHEET + '」を整えました';
}

// エディタで実行して確かめる用: 1件テスト投稿を書き込み、その行を返す（確認後はその行を消してください）
function testSubmitFeedback() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var res = submitFeedback(ss, { type: '要望', page: 'テスト', tab: '計算', target: 'テスト項目', mode: '小児', text: '=これはテスト投稿です（消してください）', cid: 'test-device', ver: 'test', ua: 'Mozilla/5.0 (iPhone) Safari/605' });
  var sh = ss.getSheetByName(FEEDBACK_SHEET);
  Logger.log(JSON.stringify(res));
  Logger.log(JSON.stringify(sh.getRange(sh.getLastRow(), 1, 1, sh.getLastColumn()).getValues()[0]));
  return res;
}


// ===================== アカウント（Firebase Authentication） =====================
// ログイン・登録・確認メール・パスワード再設定は Firebase が受け持ち、パスワードはここに来ない。
// 画面から届く IDトークンを Google の窓口（accounts:lookup）で確かめ、メールアドレスを得る。
// スクリプトプロパティ FIREBASE_API_KEY（Firebaseのウェブ用APIキー。公開されてよい値）が
// 入っていないあいだは、アカウントの仕組みは無効（削除は従来どおり誰でもできる）。

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// アカウントの仕組みは常に有効（シートとGASのアカウント）。AUTH_DISABLED=1 のスクリプトプロパティで一時的に切れる
function authEnabled_() {
  return PropertiesService.getScriptProperties().getProperty('AUTH_DISABLED') !== '1';
}

// 戻り値: { uid, email, emailVerified } または null（トークンが無い・期限切れ・偽物）
function verifyAccount_(idToken) {
  idToken = String(idToken || '');
  if (!idToken || idToken.length > 5000) return null;
  if (idToken.indexOf('g1.') === 0) return verifySession_(idToken);
  // ここから下は Firebase に切り替えたとき用（FIREBASE_API_KEY があるときだけ使う）
  var key = PropertiesService.getScriptProperties().getProperty('FIREBASE_API_KEY');
  if (!key) return null;
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken);
  var cacheKey = 'acc_' + Utilities.base64EncodeWebSafe(digest);
  var cache = CacheService.getScriptCache();
  var hit = cache.get(cacheKey);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + encodeURIComponent(key), {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ idToken: idToken })
  });
  if (res.getResponseCode() !== 200) return null;
  var body; try { body = JSON.parse(res.getContentText()); } catch (e) { return null; }
  var u = body && body.users && body.users[0];
  if (!u || !u.localId || u.disabled) return null;
  var acc = { uid: String(u.localId), email: String(u.email || '').toLowerCase(), emailVerified: !!u.emailVerified };
  // IDトークンは1時間有効。確かめた結果は5分だけ覚えて、毎回の問い合わせを省く
  cache.put(cacheKey, JSON.stringify(acc), 300);
  return acc;
}

// 「アカウント権限」シート: メールアドレス / 権限 / 有効（◯で有効） / メモ
// 権限は4段階（上が下の権限をすべて持つ）:
//   上位管理者 … アカウントの管理（承認・停止・権限の変更）。アプリの accounts.html
//   管理者     … マスタの編集（master.html）と事案の削除
//   メンバー   … 病院のスタッフ（小児振り返り。事案の読み取りは今は公開のままなので、閉じたときに入れる人）
//   一般       … ポケット支援ツールだけ（シートに無い人・有効が◯でない人もこれ）
// 古い名前も読める: 編集可・削除可 → 管理者、閲覧 → メンバー（V6.62までの「管理者」は上位管理者に書き換え済み）
var ROLE_NAMES = ['一般', 'メンバー', '管理者', '上位管理者'];
var ROLE_ALIASES = { '編集可': '管理者', '削除可': '管理者', '閲覧': 'メンバー' };
function normRole_(r) { r = String(r || '').trim(); if (ROLE_ALIASES[r]) r = ROLE_ALIASES[r]; return ROLE_NAMES.indexOf(r) === -1 ? '一般' : r; }
function roleRank_(r) { return ROLE_NAMES.indexOf(normRole_(r)); }
function ensureAccountSheet_(ss) {
  return ensureSheetWithHeaders(ss, 'アカウント権限', ['メールアドレス', '権限', '有効', 'メモ']);
}
function accountRole_(ss, email) {
  email = String(email || '').trim().toLowerCase();
  if (!email) return '';
  var sh = ss.getSheetByName('アカウント権限');
  if (!sh) return '';
  var hm = getHeaderMap(sh); var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(safeGet(data[i], hm, 'メールアドレス')).trim().toLowerCase() !== email) continue;
    if (String(safeGet(data[i], hm, '有効')).trim() !== '◯') return '一般';
    return normRole_(safeGet(data[i], hm, '権限'));
  }
  return '一般';
}

// お気に入り・メモ: 端末とシートの内容を、項目ごとに新しい方を残して合わせる。
// 形 { fav:{キー:時刻}, favDel:{キー:時刻}, memo:{キー:{t,at}}, memoDel:{キー:時刻} }
var USER_DATA_MAX_CHARS = 45000; // セルは5万字まで
var USER_KEY_RE = /^(peds|adult)\|[dse]\|.{1,150}$/;
function mergeUserData_(a, b) {
  var out = { fav: {}, favDel: {}, memo: {}, memoDel: {} };
  var now = Date.now(), keepDel = 90 * 24 * 3600 * 1000;
  function t(v) { var n = Number(v); return isFinite(n) && n > 0 && n < now + 86400000 ? n : 0; }
  [a, b].forEach(function (d) {
    if (!d || typeof d !== 'object') return;
    ['fav', 'favDel', 'memoDel'].forEach(function (f) {
      var src = d[f] && typeof d[f] === 'object' ? d[f] : {};
      Object.keys(src).forEach(function (k) { if (USER_KEY_RE.test(k) && t(src[k]) > (out[f][k] || 0)) out[f][k] = t(src[k]); });
    });
    var mm = d.memo && typeof d.memo === 'object' ? d.memo : {};
    Object.keys(mm).forEach(function (k) {
      var m = mm[k]; if (!USER_KEY_RE.test(k) || !m || typeof m.t !== 'string' || !m.t.trim()) return;
      var at = t(m.at); if (!out.memo[k] || at > out.memo[k].at) out.memo[k] = { t: m.t.slice(0, 300), at: at };
    });
  });
  Object.keys(out.favDel).forEach(function (k) { if (out.fav[k] && out.fav[k] > out.favDel[k]) delete out.favDel[k]; else { delete out.fav[k]; if (now - out.favDel[k] > keepDel) delete out.favDel[k]; } });
  Object.keys(out.memoDel).forEach(function (k) { if (out.memo[k] && out.memo[k].at > out.memoDel[k]) delete out.memoDel[k]; else { delete out.memo[k]; if (now - out.memoDel[k] > keepDel) delete out.memoDel[k]; } });
  return out;
}

function syncUserData_(ss, p) {
  if (!authEnabled_()) return { status: "error", code: "auth_disabled", message: "アカウントの仕組みはまだ準備中です" };
  var acc = verifyAccount_(p.idToken);
  if (!acc) return { status: "error", code: "login_required", message: "ログインが必要です" };
  if (!acc.emailVerified) return { status: "error", code: "email_unverified", message: "メールアドレスの確認が済んでいません" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { status: "error", code: "busy", message: "混み合っています。少しあとで同期します" };
  try {
    var sh = ensureSheetWithHeaders(ss, '利用者データ', ['利用者ID', 'メールアドレス', '更新日時', 'データ']);
    var hm = getHeaderMap(sh); var data = sh.getDataRange().getValues(); var rowNo = -1, stored = null;
    for (var i = 1; i < data.length; i++) {
      if (String(safeGet(data[i], hm, '利用者ID')) === acc.uid) { rowNo = i + 1; try { stored = JSON.parse(safeGet(data[i], hm, 'データ') || 'null'); } catch (e) { stored = null; } break; }
    }
    var merged = mergeUserData_(stored, p.data);
    var json = JSON.stringify(merged);
    if (json.length > USER_DATA_MAX_CHARS) return { status: "error", code: "too_large", message: "お気に入り・メモが多すぎて保存できません（メモを減らしてください）" };
    var stamp = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss");
    if (rowNo === -1) {
      sh.appendRow(createRowData(hm, { '利用者ID': acc.uid, 'メールアドレス': acc.email, '更新日時': stamp, 'データ': "'" + json }));
    } else if (json !== JSON.stringify(mergeUserData_(stored, null))) {
      sh.getRange(rowNo, hm['更新日時'] + 1).setValue(stamp);
      sh.getRange(rowNo, hm['データ'] + 1).setValue("'" + json);
      if (hm.hasOwnProperty('メールアドレス')) sh.getRange(rowNo, hm['メールアドレス'] + 1).setValue(acc.email);
    }
    return { status: "success", data: merged };
  } finally { lock.releaseLock(); }
}

// 一度だけエディタから実行: 「アカウント権限」と「利用者データ」のシートを作る
function setupAccountSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureAccountSheet_(ss);
  ensureSheetWithHeaders(ss, '利用者データ', ['利用者ID', 'メールアドレス', '更新日時', 'データ']);
}

// 確認用（エディタから実行）: 同期の合わせ方が期待どおりか
function testMergeUserData() {
  var now = Date.now();
  var a = { fav: { 'peds|d|A': now - 1000 }, favDel: {}, memo: { 'peds|d|A': { t: '古い', at: now - 5000 } }, memoDel: {} };
  var b = { fav: {}, favDel: { 'peds|d|A': now - 500 }, memo: { 'peds|d|A': { t: '新しい', at: now - 100 } }, memoDel: {} };
  var m = mergeUserData_(a, b);
  Logger.log(JSON.stringify(m));
  if (m.fav['peds|d|A'] || m.memo['peds|d|A'].t !== '新しい') throw new Error('合わせ方がおかしい');
}


// ===================== アカウント（スプレッドシートとGAS） =====================
// ヘリツール（dr-heli-app）と同じく「メール＋パスワード、署名付きトークン、メールで再設定」の形。そこから強めた点:
//  - パスワード: 端末ごとのソルト（ランダム）＋ペッパー（スクリプトプロパティ AUTH_PEPPER、シートには無い）＋
//    HMAC-SHA256 を繰り返す PBKDF2。保存形式 "pbkdf2$回数$ソルト$ハッシュ" なので回数は後から上げられる
//  - 登録はメールの確認リンクを開いて有効になる（他人のメールで先に登録されるのを防ぐ）
//  - 5回続けて間違えると15分ロック。確認・再設定メールは1アドレス1時間3通、全体で1日60通まで
//  - ログインは30日で切れる。パスワードの再設定・「すべての端末からログアウト」で古いトークンは無効
//  - 削除などの権限は「アカウント権限」シート（管理者が入れる）。アカウントがあるだけでは付かない
// 後で Firebase に移るときは、画面の js/auth.js の mode を変え、verifyAccount_ の Firebase 側を使う。

var ACC_SHEET = 'アカウント';
var ACC_HEADERS = ['メールアドレス', 'ユーザー名', 'パスワード', '状態', '失敗回数', 'ロック解除', 'トークン版', '登録日時', '最終ログイン'];
var PBKDF2_ITER = 3000;            // 1回のログインで繰り返す回数（GASで1秒前後）
var SESSION_DAYS = 30;
var LOCK_AFTER = 5, LOCK_MIN = 15;
var MAIL_PER_ADDR_HOUR = 3, MAIL_PER_DAY = 60;
var SIGNUP_PER_DAY = 30; // メールなしの登録申請の1日の上限（シートが埋まらないように）
// 確認メール・再設定メールを使うか。はじめから使う（止めるときはスクリプト プロパティ ACCOUNT_MAIL=0）。メール送信の許可が必要。
// 使わないときは、登録すると「承認待ち」になり、管理者が「アカウント」シートの状態を「有効」にすると使える。
function accountMailOn_() { return PropertiesService.getScriptProperties().getProperty('ACCOUNT_MAIL') !== '0' && mailReady_(); }
// メールを送れるか（オーナーがメール送信を許可したか）。10分覚える。送れないうちは、登録は管理者の承認で進める
function mailReady_() {
  var c = CacheService.getScriptCache(), v = c.get('mail_ready');
  if (v === null) { try { v = MailApp.getRemainingDailyQuota() > 0 ? '1' : '0'; } catch (e) { v = '0'; } c.put('mail_ready', v, 600); }
  return v === '1';
}
// 小児振り返り（ブリーフィング・デブリーフィング・事案検索・ダッシュボード）をログイン必須にするか。
// スクリプト プロパティ REVIEW_LOGIN=1 でオン。オンのときは メンバー 以上のアカウントだけが事案を読み書きできる
function reviewLoginOn_() { return PropertiesService.getScriptProperties().getProperty('REVIEW_LOGIN') === '1'; }
function reviewGate_(ss, p) {
  if (!reviewLoginOn_()) return null;
  var acc = verifyAccount_(p.idToken);
  if (!acc) return { status: "error", code: "review_login_required", message: "小児振り返りを使うにはログインが必要です" };
  if (roleRank_(accountRole_(ss, acc.email) || '一般') < 1) return { status: "error", code: "review_forbidden", message: "小児振り返りは「メンバー」以上のアカウントで使えます。上位管理者に権限の変更を頼んでください" };
  return null;
}
// 登録時のプロフィール（姓・名・所属・職種）
var PROFILE_COLS = ['姓', '名', '所属', '職種'];
function readProfile_(p) {
  var pr = { sei: fbClean(p.sei, 20), mei: fbClean(p.mei, 20), dept: fbClean(p.dept, 40), job: fbClean(p.job, 40) };
  if (!pr.sei || !pr.mei) return { error: "姓と名を入れてください" };
  if (!pr.dept) return { error: "所属を選んでください" };
  if (!pr.job) return { error: "職種を選んでください" };
  pr.name = (pr.sei + ' ' + pr.mei).slice(0, 30);
  return pr;
}
function accProfileSheet_(ss) {
  var sh = accSheet_(ss); var hm;
  PROFILE_COLS.forEach(function (c) { hm = ensureColumn(sh, c); });
  return sh;
}
function profileRow_(pr) { return pr ? { '姓': pr.sei, '名': pr.mei, '所属': pr.dept, '職種': pr.job } : {}; }

var APP_ACCOUNT_URL = 'https://sugaken411.github.io/peds-resus-app/account.html';
var ACC_EMAIL_RE = /^[^\s@,;<>"']{1,64}@[A-Za-z0-9.-]{1,190}\.[A-Za-z]{2,24}$/;

// 秘密の値は初回に自動で作ってスクリプトプロパティに置く（人が入力しない）。
// 消すと全員のパスワードとログインが使えなくなるので、消さないこと
function authSecret_(name) {
  var props = PropertiesService.getScriptProperties();
  var v = props.getProperty(name);
  if (v) return v;
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    v = props.getProperty(name);
    if (!v) { v = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid(); props.setProperty(name, v); }
    return v;
  } finally { lock.releaseLock(); }
}

function bytesToHex_(bytes) { return bytes.map(function (b) { return (b < 0 ? b + 256 : b).toString(16); }).map(function (h) { return h.length < 2 ? '0' + h : h; }).join(''); }
function hexToBytes_(hex) { var out = []; for (var i = 0; i < hex.length; i += 2) { var n = parseInt(hex.substr(i, 2), 16); out.push(n > 127 ? n - 256 : n); } return out; }

// PBKDF2-HMAC-SHA256（出力32バイト1ブロック）。鍵 = ペッパーで混ぜたパスワード
function pbkdf2_(passwordBytes, saltBytes, iter) {
  var u = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, saltBytes.concat([0, 0, 0, 1]), passwordBytes);
  var t = u.slice();
  for (var i = 1; i < iter; i++) {
    u = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, u, passwordBytes);
    for (var j = 0; j < t.length; j++) t[j] = t[j] ^ u[j];
  }
  return t.map(function (b) { return b > 127 ? b - 256 : (b < -128 ? b + 256 : b); });
}
function pepperedKey_(password) {
  return Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, Utilities.newBlob(String(password)).getBytes(), Utilities.newBlob(authSecret_('AUTH_PEPPER')).getBytes());
}
function hashPassword_(password) {
  var salt = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now()).slice(0, 16);
  var h = pbkdf2_(pepperedKey_(password), salt, PBKDF2_ITER);
  return 'pbkdf2$' + PBKDF2_ITER + '$' + bytesToHex_(salt) + '$' + bytesToHex_(h);
}
function checkPassword_(password, stored) {
  var p = String(stored || '').split('$');
  if (p.length !== 4 || p[0] !== 'pbkdf2') return false;
  var h = bytesToHex_(pbkdf2_(pepperedKey_(password), hexToBytes_(p[2]), Number(p[1])));
  var diff = h.length ^ p[3].length; for (var i = 0; i < h.length && i < p[3].length; i++) diff |= h.charCodeAt(i) ^ p[3].charCodeAt(i);
  return diff === 0;
}

// 署名付きトークン g1.<中身>.<署名>
function b64u_(str) { return Utilities.base64EncodeWebSafe(str, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function unb64u_(str) { while (str.length % 4) str += '='; return Utilities.newBlob(Utilities.base64DecodeWebSafe(str)).getDataAsString(); }
function signTok_(obj) {
  var body = b64u_(JSON.stringify(obj));
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('g1.' + body, authSecret_('AUTH_SECRET'))).replace(/=+$/, '');
  return 'g1.' + body + '.' + sig;
}
function readTok_(tok, purpose) {
  var p = String(tok || '').split('.');
  if (p.length !== 3 || p[0] !== 'g1' || p[1].length > 3000) return null;
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('g1.' + p[1], authSecret_('AUTH_SECRET'))).replace(/=+$/, '');
  if (sig !== p[2]) return null;
  var o; try { o = JSON.parse(unb64u_(p[1])); } catch (e) { return null; }
  if (!o || o.p !== purpose || !o.exp || Date.now() > o.exp) return null;
  return o;
}

function accSheet_(ss) { return ensureSheetWithHeaders(ss, ACC_SHEET, ACC_HEADERS); }
function accFind_(ss, email) {
  var sh = accSheet_(ss); var hm = getHeaderMap(sh); var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) if (String(safeGet(data[i], hm, 'メールアドレス')).trim().toLowerCase() === email) return { sh: sh, hm: hm, row: i + 1, v: data[i] };
  return { sh: sh, hm: hm, row: -1, v: null };
}
function accSet_(a, col, val) { a.sh.getRange(a.row, a.hm[col] + 1).setValue(val); }
function accId_(email) { return 'g:' + bytesToHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'acc|' + email)).slice(0, 24); }
function nowStr_() { return Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm:ss"); }

// ログイン中のトークン → { uid, email, emailVerified }。トークン版が変わっていたら無効
function verifySession_(tok) {
  var o = readTok_(tok, 's');
  if (!o) return null;
  var cache = CacheService.getScriptCache(); var ck = 'accv_' + accId_(o.e);
  var ver = cache.get(ck);
  if (ver === null) {
    var a = accFind_(SpreadsheetApp.getActiveSpreadsheet(), o.e);
    if (!a.v || String(safeGet(a.v, a.hm, '状態')) !== '有効') return null;
    ver = String(safeGet(a.v, a.hm, 'トークン版') || '1');
    cache.put(ck, ver, 300);
  }
  if (String(o.v) !== ver) return null;
  return { uid: accId_(o.e), email: o.e, emailVerified: true, name: o.n || '' };
}

function mailAllowed_(email) {
  var cache = CacheService.getScriptCache();
  var k1 = 'accm_' + accId_(email), k2 = 'accm_day_' + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd");
  var n1 = Number(cache.get(k1) || 0), n2 = Number(cache.get(k2) || 0);
  if (n1 >= MAIL_PER_ADDR_HOUR || n2 >= MAIL_PER_DAY || MailApp.getRemainingDailyQuota() < 5) return false;
  cache.put(k1, String(n1 + 1), 3600); cache.put(k2, String(n2 + 1), 86400);
  return true;
}
function sendAccMail_(email, subject, body) {
  MailApp.sendEmail({ to: email, subject: '[小児救急ポケット] ' + subject, body: body + '\n\n※心当たりがない場合は、このメールは無視してください。\n小児救急ポケット' });
}
function pwProblem_(pw) {
  pw = String(pw || '');
  if (pw.length < 8 || pw.length > 128) return 'パスワードは8文字以上にしてください';
  if (!/[A-Za-z]/.test(pw) || !/[0-9]/.test(pw)) return 'パスワードは英字と数字を混ぜてください';
  return '';
}
function sessionFor_(a, email) {
  var ver = String(safeGet(a.v, a.hm, 'トークン版') || '1');
  var name = String(safeGet(a.v, a.hm, 'ユーザー名') || '');
  var exp = Date.now() + SESSION_DAYS * 86400000;
  return { status: "success", token: signTok_({ p: 's', e: email, v: ver, n: name, exp: exp }), email: email, name: name, exp: exp, role: accountRole_(SpreadsheetApp.getActiveSpreadsheet(), email) || '一般' };
}

function handleAuthAction_(ss, p) {
  var act = String(p.action);
  var email = String(p.email || '').trim().toLowerCase();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { status: "error", code: "busy", message: "混み合っています。少し待ってからお試しください" };
  try {
    if (act === 'auth_register') {
      if (!ACC_EMAIL_RE.test(email)) return { status: "error", message: "メールアドレスの形が正しくありません" };
      var prob = pwProblem_(p.password); if (prob) return { status: "error", message: prob };
      var name = fbClean(p.name, 30), prof = null;
      if (p.sei !== undefined || p.mei !== undefined) { prof = readProfile_(p); if (prof.error) return { status: "error", message: prof.error }; name = prof.name; accProfileSheet_(ss); }
      var a = accFind_(ss, email);
      if (a.v && String(safeGet(a.v, a.hm, '状態')) === '有効') return { status: "error", message: "このメールアドレスはすでに登録されています。ログインしてください" };
      if (!accountMailOn_()) {
        // メールなし: 管理者の承認で使えるようにする。申請中の行は上書きしない（他人がパスワードを差し替えられないように）
        if (a.v) return { status: "error", message: "このメールアドレスは登録の申請中です。管理者の承認をお待ちください（やり直すときは管理者に連絡してください）" };
        var sc = CacheService.getScriptCache(), sk = 'accsignup_' + Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd");
        var sn = Number(sc.get(sk) || 0);
        if (sn >= SIGNUP_PER_DAY) return { status: "error", message: "今日の登録申請が多いため、明日もう一度お試しください" };
        sc.put(sk, String(sn + 1), 86400);
        a.sh.appendRow(createRowData(a.hm, Object.assign({ 'メールアドレス': email, 'ユーザー名': name, 'パスワード': hashPassword_(p.password), '状態': '承認待ち', '失敗回数': 0, 'トークン版': 1, '登録日時': nowStr_() }, profileRow_(prof))));
        return { status: "success", approval: true, message: "登録を受け付けました。管理者が承認すると、このメールアドレスとパスワードでログインできます" };
      }
      if (!mailAllowed_(email)) return { status: "error", message: "確認メールを送れる回数を超えました。1時間ほどあけてお試しください" };
      var hash = hashPassword_(p.password);
      if (a.row === -1) {
        a.sh.appendRow(createRowData(a.hm, { 'メールアドレス': email, 'ユーザー名': name, 'パスワード': hash, '状態': '確認待ち', '失敗回数': 0, 'トークン版': 1, '登録日時': nowStr_() }));
      } else { accSet_(a, 'パスワード', hash); accSet_(a, 'ユーザー名', name); accSet_(a, '状態', '確認待ち'); }
      var vt = signTok_({ p: 'verify', e: email, h: hash.slice(-16), exp: Date.now() + 24 * 3600000 });
      try {
        sendAccMail_(email, 'メールアドレスの確認', (name ? name + ' さん\n\n' : '') + '登録ありがとうございます。次のリンクを24時間以内に開くと、アカウントが使えるようになります。\n\n' + APP_ACCOUNT_URL + '#verify=' + vt);
      } catch (me) { Logger.log('確認メール送信失敗: ' + me); return { status: "error", message: "確認メールを送れませんでした。時間をおいてお試しください" }; }
      return { status: "success", message: "確認メールを送りました。メールのリンクを24時間以内に開くと使えるようになります" };
    }
    // メールから始める登録: ① メールアドレスだけ受け取り、登録用リンクを送る
    if (act === 'auth_signup_start') {
      if (!accountMailOn_()) return { status: "error", code: "mail_off", message: "今はメールでの登録を受け付けていません" };
      if (!ACC_EMAIL_RE.test(email)) return { status: "error", message: "メールアドレスの形が正しくありません" };
      var same = { status: "success", message: "登録用のリンクをメールで送りました。24時間以内に開いて、続きを入力してください（届かないときは迷惑メールも確かめてください）" };
      var as = accFind_(ss, email);
      // すでに使えるアカウントがあるときも同じ返事（登録の有無を外から分からないように）。メールは送らない
      if (as.v && String(safeGet(as.v, as.hm, '状態')) === '有効') return same;
      if (!mailAllowed_(email)) return { status: "error", message: "メールを送れる回数を超えました。1時間ほどあけてお試しください" };
      var st = signTok_({ p: 'signup', e: email, exp: Date.now() + 24 * 3600000 });
      try {
        sendAccMail_(email, '登録の続き', '小児救急ポケットへの登録を受け付けました。次のリンクを24時間以内に開き、氏名・所属・職種・パスワードを入れると登録が終わります。\n\n' + APP_ACCOUNT_URL + '#signup=' + st);
      } catch (me0) { Logger.log('登録メール送信失敗: ' + me0); return { status: "error", message: "メールを送れませんでした。時間をおいてお試しください" }; }
      return same;
    }
    // ② メールのリンクから、氏名・所属・職種・パスワードを受け取って登録を終える（メールが届いた＝本人確認済み）
    if (act === 'auth_signup_complete') {
      var os = readTok_(p.token, 'signup');
      if (!os) return { status: "error", message: "リンクが無効か、期限が切れています。もう一度メールアドレスから登録してください" };
      var probS = pwProblem_(p.password); if (probS) return { status: "error", message: probS };
      var prS = readProfile_(p); if (prS.error) return { status: "error", message: prS.error };
      accProfileSheet_(ss);
      var ac = accFind_(ss, os.e);
      if (ac.v && String(safeGet(ac.v, ac.hm, '状態')) === '有効') return { status: "error", message: "このメールアドレスはもう登録が終わっています。ログインしてください" };
      var hashS = hashPassword_(p.password);
      var rowS = Object.assign({ 'メールアドレス': os.e, 'ユーザー名': prS.name, 'パスワード': hashS, '状態': '有効', '失敗回数': 0, 'ロック解除': '', '最終ログイン': nowStr_() }, profileRow_(prS));
      if (ac.row === -1) {
        rowS['トークン版'] = 1; rowS['登録日時'] = nowStr_();
        ac.sh.appendRow(createRowData(ac.hm, rowS));
        ac = accFind_(ss, os.e);
      } else {
        rowS['トークン版'] = Number(safeGet(ac.v, ac.hm, 'トークン版') || 1) + 1;
        Object.keys(rowS).forEach(function (k) { if (ac.hm.hasOwnProperty(k)) { accSet_(ac, k, rowS[k]); ac.v[ac.hm[k]] = rowS[k]; } });
        CacheService.getScriptCache().remove('accv_' + accId_(os.e));
      }
      return sessionFor_(ac, os.e);
    }
    if (act === 'auth_verify') {
      var o = readTok_(p.token, 'verify');
      if (!o) return { status: "error", message: "リンクが無効か、期限が切れています。もう一度登録してください" };
      var a2 = accFind_(ss, o.e);
      if (!a2.v || String(safeGet(a2.v, a2.hm, 'パスワード')).slice(-16) !== o.h) return { status: "error", message: "このリンクはもう使えません。もう一度登録してください" };
      if (String(safeGet(a2.v, a2.hm, '状態')) !== '有効') { accSet_(a2, '状態', '有効'); CacheService.getScriptCache().remove('accv_' + accId_(o.e)); }
      a2.v[a2.hm['状態']] = '有効';
      accSet_(a2, '最終ログイン', nowStr_());
      return sessionFor_(a2, o.e);
    }
    if (act === 'auth_login') {
      var a3 = accFind_(ss, email);
      var ng = { status: "error", message: "メールアドレスかパスワードが違います" };
      if (!a3.v) { pbkdf2_(pepperedKey_(String(p.password || '')), [1, 2, 3, 4], PBKDF2_ITER); return ng; } // 登録の有無で時間が変わらないように
      var until = Number(safeGet(a3.v, a3.hm, 'ロック解除') || 0);
      if (until && Date.now() < until) return { status: "error", code: "locked", message: "何度も間違えたため、" + Math.ceil((until - Date.now()) / 60000) + "分ほどログインできません" };
      if (!checkPassword_(p.password, safeGet(a3.v, a3.hm, 'パスワード'))) {
        var fails = Number(safeGet(a3.v, a3.hm, '失敗回数') || 0) + 1;
        accSet_(a3, '失敗回数', fails >= LOCK_AFTER ? 0 : fails);
        if (fails >= LOCK_AFTER) { accSet_(a3, 'ロック解除', Date.now() + LOCK_MIN * 60000); return { status: "error", code: "locked", message: "何度も間違えたため、" + LOCK_MIN + "分ほどログインできません" }; }
        return ng;
      }
      var st3 = String(safeGet(a3.v, a3.hm, '状態'));
      if (st3 === '承認待ち') return { status: "error", code: "pending", message: "管理者の承認待ちです。承認されるとログインできます" };
      if (st3 !== '有効' && st3 !== '確認待ち') return { status: "error", code: "disabled", message: "このアカウントは今使えません。管理者に連絡してください" };
      if (st3 !== '有効') return { status: "error", code: "unverified", message: "メールアドレスの確認がまだです。届いたメールのリンクを開いてください（届かないときは、もう一度「新規登録」してください）" };
      accSet_(a3, '失敗回数', 0); accSet_(a3, 'ロック解除', ''); accSet_(a3, '最終ログイン', nowStr_());
      return sessionFor_(a3, email);
    }
    if (act === 'auth_request_reset') {
      if (!accountMailOn_()) return { status: "error", message: "今はメールを送っていません。パスワードを忘れたときは管理者に連絡してください（管理者がアカウントの行を消すと、もう一度登録できます）" };
      var a4 = accFind_(ss, email);
      // 登録の有無を外から分からないよう、いつも同じ返事にする
      if (a4.v && String(safeGet(a4.v, a4.hm, '状態')) === '有効' && mailAllowed_(email)) {
        var rt = signTok_({ p: 'reset', e: email, h: String(safeGet(a4.v, a4.hm, 'パスワード')).slice(-16), exp: Date.now() + 30 * 60000 });
        try { sendAccMail_(email, 'パスワードの再設定', 'パスワードを作り直すには、次のリンクを30分以内に開いてください。\n\n' + APP_ACCOUNT_URL + '#reset=' + rt); } catch (me2) { Logger.log('再設定メール送信失敗: ' + me2); }
      }
      return { status: "success" };
    }
    if (act === 'auth_reset_password') {
      var o2 = readTok_(p.token, 'reset');
      if (!o2) return { status: "error", message: "リンクが無効か、期限が切れています。もう一度「パスワードを忘れたとき」から送ってください" };
      var prob2 = pwProblem_(p.password); if (prob2) return { status: "error", message: prob2 };
      var a5 = accFind_(ss, o2.e);
      if (!a5.v || String(safeGet(a5.v, a5.hm, 'パスワード')).slice(-16) !== o2.h) return { status: "error", message: "このリンクはもう使えません" };
      var ver5 = Number(safeGet(a5.v, a5.hm, 'トークン版') || 1) + 1;
      var hash5 = hashPassword_(p.password);
      accSet_(a5, 'パスワード', hash5); accSet_(a5, 'トークン版', ver5); accSet_(a5, '失敗回数', 0); accSet_(a5, 'ロック解除', '');
      CacheService.getScriptCache().remove('accv_' + accId_(o2.e));
      a5.v[a5.hm['トークン版']] = ver5; a5.v[a5.hm['パスワード']] = hash5;
      return sessionFor_(a5, o2.e);
    }
    if (act === 'auth_logout_all') {
      var me = verifySession_(p.idToken);
      if (!me) return { status: "error", code: "login_required", message: "ログインが必要です" };
      var a6 = accFind_(ss, me.email);
      accSet_(a6, 'トークン版', Number(safeGet(a6.v, a6.hm, 'トークン版') || 1) + 1);
      CacheService.getScriptCache().remove('accv_' + me.uid);
      return { status: "success" };
    }
    return { status: "error", message: "不明な操作です" };
  } finally { lock.releaseLock(); }
}

// 確認用（エディタから実行）: ハッシュの時間と照合
function testAccountHash() {
  var t = Date.now(); var h = hashPassword_('test1234'); var t1 = Date.now() - t;
  t = Date.now(); var ok = checkPassword_('test1234', h), ng = checkPassword_('test1235', h); var t2 = Date.now() - t;
  Logger.log('hash ' + t1 + 'ms, check x2 ' + t2 + 'ms, ok=' + ok + ', ng=' + ng);
  if (!ok || ng) throw new Error('照合がおかしい');
}


// ===================== マスタの編集（アプリの「マスタデータ管理」画面 master.html から） =====================
// ログインして「アカウント権限」シートで 権限=管理者 か 上位管理者（有効=◯）の人だけが使える。
// 列は位置＋見出し名で指定し（セットは同じ見出しが並ぶため）、行は読んだときの内容の指紋で
// 「その間に誰かが変えていないか」を確かめてから書く。変更は1項目ずつ「マスタ変更履歴」に残す。
// 行は消さず、「無効」列に◯を入れて配信から外す（戻すときは◯を消す）。
var MASTER_HIST_SHEET = 'マスタ変更履歴';
var MASTER_HIST_HEADERS = ['日時', '編集者', '表', 'シート', '行', '操作', '名前', '項目', '変更前', '変更後', '理由', '要確認', '確認者', '確認日時'];
// 量・サイズの変更と無効・有効は「要確認」。編集した人とは別の管理者が master.html で「確認した」を押すと確認者・確認日時が入る
var MASTER_RECENT_DAYS = 30; // ポケットに「最近の変更」として出す日数（確認待ちは日数に関係なく出す）
var MASTER_OFF_COL = '無効';
function steps_(n) { var a = []; for (var i = 1; i <= n; i++) a.push('Step' + i); return a; }
// key: 一覧で名前として出す列 / need: 空にできない列 / num: 数値（0以上）だけの列 / safety: 量・サイズに関わる列（変えるときは理由が必要、2倍以上・半分以下は確認が必要）
// pairs: [下限,上限] / uniq: 他の有効な行と同じ値にできない列 / list: 同じ見出しが並ぶ列をまとめて扱う / off: 無効にできる
var MASTER_TABLES = {
  S: { sheet: 'マスタ＿薬品単発', label: '薬剤（単発）', key: ['表示名', '商品名(代表)'], need: ['商品名(代表)'], uniq: '表示名', off: true,
    num: ['標準投与量', '製品用量', '製品容量(mL)', '最大投与量(上限)'],
    safety: ['標準投与量', '投与量単位', '製品用量', '製品単位', '製品容量(mL)', '最大投与量(上限)', '組成・希釈方法'] },
  C: { sheet: 'マスタ＿薬品持続', label: '薬剤（持続）', key: ['表示名', '商品名(代表)'], need: ['商品名(代表)'], uniq: '表示名', off: true,
    num: ['原液薬量', '総液量'].concat(steps_(10)),
    safety: ['原液薬量', '薬量単位', '総液量', '液量単位', '処方単位', '組成・希釈（表示用）'].concat(steps_(10)) },
  E: { sheet: 'マスタ＿物品', label: '物品', key: ['大項目', 'サイズ・規格'], need: ['大項目'], off: true,
    num: ['対象体重_下限(kg)', '対象体重_上限(kg)', '対象身長_下限(cm)', '対象身長_上限(cm)', '対象年齢_下限(歳)', '対象年齢_上限(歳)'],
    safety: ['サイズ・規格', '単位', '対象体重_下限(kg)', '対象体重_上限(kg)', '対象身長_下限(cm)', '対象身長_上限(cm)', '対象年齢_下限(歳)', '対象年齢_上限(歳)'],
    pairs: [['対象体重_下限(kg)', '対象体重_上限(kg)'], ['対象身長_下限(cm)', '対象身長_上限(cm)'], ['対象年齢_下限(歳)', '対象年齢_上限(歳)']] },
  SET: { sheet: 'マスタ＿セット', label: 'セット', key: ['セット名'], need: ['セット名'], uniq: 'セット名', off: true, list: '含まれる項目名' },
  A: { book: 'adult', sheet: '成人データ', label: '成人データ', key: ['表示名'], need: ['表示名'], off: true,
    num: ['標準投与量', '製品用量', '製品容量(mL)', '最大投与量(上限)', '対象体重_下限(kg)', '対象体重_上限(kg)'].concat(steps_(10)),
    safety: ['標準投与量', '投与量単位', '製品用量', '製品単位', '製品容量(mL)', '最大投与量(上限)', '組成・希釈', 'サイズ・規格', '対象体重_下限(kg)', '対象体重_上限(kg)'].concat(steps_(10)),
    pairs: [['対象体重_下限(kg)', '対象体重_上限(kg)']] },
  VENT: { sheet: 'マスタ＿人工呼吸器', label: '人工呼吸器', key: ['メーカー', '機種'], need: ['メーカー', '機種'], off: true, safety: ['対象体重_下限(kg)', '対象体重_上限(kg)'] },
  T: { sheet: 'マスタ＿検査', label: '検査の基準値', key: ['検査項目名'], need: ['検査項目名'], off: true, safety: ['正常値下限', '正常値上限', '単位'] },
  V: { sheet: 'マスタ＿小児基準値', label: '年齢別バイタル', key: ['判定項目', '年齢下限', '年齢上限'], need: ['判定項目'],
    num: ['年齢下限', '年齢上限', '正常値下限', '正常値上限', 'スコア1しきい値', 'スコア2しきい値', 'スコア3しきい値'],
    safety: ['年齢下限', '年齢上限', '正常値下限', '正常値上限', 'スコア1しきい値', 'スコア2しきい値', 'スコア3しきい値'],
    pairs: [['年齢下限', '年齢上限'], ['正常値下限', '正常値上限']] },
  BW: { sheet: 'マスタ＿体格', label: '体格（年齢→体重・身長）', key: ['月齢'], need: ['月齢'], numRe: '^(月齢|男子_|女子_)', safetyRe: '^(月齢|男子_|女子_)' },
  TX: { sheet: 'マスタ＿処置', label: '処置', key: ['大項目', '中項目', '選択肢'] },
  CFG: { sheet: 'マスタ＿設定', label: '計算の設定', key: ['設定キー'], need: ['設定キー'], uniq: '設定キー', safety: ['値'] },
  STAFF: { sheet: 'マスタ＿スタッフ', label: 'スタッフ', key: ['フルネーム(選択用)', '職種'], need: ['フルネーム(選択用)'], uniq: 'フルネーム(選択用)', off: true }
};

// 配信（getMasterData / getAdultData）で外す行か
function masterOff_(r, hm) {
  if (!hm || !hm.hasOwnProperty(MASTER_OFF_COL)) return false;
  var v = String(r[hm[MASTER_OFF_COL]] == null ? '' : r[hm[MASTER_OFF_COL]]).trim();
  return ['◯', '○', '〇', 'TRUE', 'true', '1'].indexOf(v) !== -1;
}

function mNorm_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) {
    var hm = Utilities.formatDate(v, "Asia/Tokyo", "HH:mm");
    return Utilities.formatDate(v, "Asia/Tokyo", hm === '00:00' ? 'yyyy/MM/dd' : 'yyyy/MM/dd HH:mm');
  }
  return String(v);
}
function mHash_(vals) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(vals), Utilities.Charset.UTF_8);
  return bytesToHex_(d).slice(0, 20);
}
function mClean_(v) {
  return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').replace(/\r\n?/g, '\n').trim().slice(0, 3000);
}
function mIsNum_(s) { return /^(\d+(\.\d+)?|\.\d+)$/.test(String(s).trim()); }
// シートに書く値: 数字だけなら数値、それ以外は文字として（日付・数式・%などに化けないよう ' を付ける）
function mCellVal_(s, numCol) {
  s = String(s == null ? '' : s);
  if (s === '') return '';
  if (numCol) return Number(s);
  // 先頭が0の番号（電話・コード）や長い数字は文字のまま
  if (/^-?(0|[1-9]\d{0,13})(\.\d+)?$/.test(s)) return Number(s);
  return "'" + s;
}
function mBook_(conf) { return conf.book === 'adult' ? SpreadsheetApp.openById(ADULT_SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function mIn_(name, list, re) { return (list || []).indexOf(name) !== -1 || (re ? new RegExp(re).test(name) : false); }
function mConfInfo_(id, conf) {
  return { id: id, label: conf.label, sheet: conf.sheet, key: conf.key || [], need: conf.need || [], num: conf.num || [], numRe: conf.numRe || '', safety: conf.safety || [], safetyRe: conf.safetyRe || '', pairs: conf.pairs || [], uniq: conf.uniq || '', list: conf.list || '', off: !!conf.off };
}
function mTables_() { return Object.keys(MASTER_TABLES).map(function (k) { return { id: k, label: MASTER_TABLES[k].label }; }); }

// ログインと権限の確認。戻り値 { acc, role } または { error }
function masterAuth_(ss, p) {
  if (!authEnabled_()) return { error: { status: "error", code: "auth_disabled", message: "アカウントの仕組みが止まっています" } };
  var acc = verifyAccount_(p.idToken);
  if (!acc) return { error: { status: "error", code: "login_required", message: "マスタを編集するにはログインが必要です" } };
  if (!acc.emailVerified) return { error: { status: "error", code: "email_unverified", message: "メールアドレスの確認が済んでいません" } };
  var role = accountRole_(ss, acc.email);
  if (roleRank_(role) < 2) return { error: { status: "error", code: "forbidden", message: "マスタを編集できるのは「管理者」以上のアカウントだけです（上位管理者に権限の変更を頼んでください）", email: acc.email, role: role } };
  return { acc: acc, role: role };
}

function mReadSheet_(conf) {
  var sh = mBook_(conf).getSheetByName(conf.sheet);
  if (!sh) throw new Error('シート「' + conf.sheet + '」が見つかりません');
  var lastCol = Math.max(sh.getLastColumn(), 1), lastRow = sh.getLastRow();
  var vals = lastRow > 0 ? sh.getRange(1, 1, lastRow, lastCol).getValues() : [[]];
  var headers = (vals[0] || []).map(function (h) { return String(h == null ? '' : h).trim(); });
  return { sh: sh, headers: headers, vals: vals, lastCol: lastCol, lastRow: lastRow };
}
function mRowNorm_(row, n) { var out = []; for (var i = 0; i < n; i++) out.push(mNorm_(row ? row[i] : '')); return out; }

function masterFetch_(ss, p) {
  var au = masterAuth_(ss, p); if (au.error) return au.error;
  var id = String(p.t || ''); var conf = MASTER_TABLES[id];
  if (!conf) return { status: "success", tables: mTables_(), role: au.role, email: au.acc.email };
  var d = mReadSheet_(conf); var rows = [];
  for (var i = 1; i < d.vals.length; i++) {
    var v = mRowNorm_(d.vals[i], d.lastCol);
    if (v.join('') === '') continue;
    rows.push({ r: i + 1, v: v, h: mHash_(v) });
  }
  return { status: "success", tables: mTables_(), role: au.role, email: au.acc.email, conf: mConfInfo_(id, conf), headers: d.headers, rows: rows, gid: d.sh.getSheetId(), book: mBook_(conf).getId() };
}

// 履歴シートに確認用の列（要確認・確認者・確認日時）が無ければ右端に足して、見出しの位置を返す
function mHistCols_(hist) {
  var hm = getHeaderMap(hist);
  MASTER_HIST_HEADERS.forEach(function (h) { if (!hm.hasOwnProperty(h)) hm = ensureColumn(hist, h); });
  return hm;
}
function mHistRead_(ss) {
  var sh = ss.getSheetByName(MASTER_HIST_SHEET);
  if (!sh || sh.getLastRow() < 2) return { sh: sh, hm: {}, vals: [], first: 2 };
  var hm = getHeaderMap(sh); var n = Math.min(sh.getLastRow() - 1, 3000); var first = sh.getLastRow() - n + 1;
  return { sh: sh, hm: hm, vals: sh.getRange(first, 1, n, sh.getLastColumn()).getValues(), first: first };
}
function mPending_(r, hm) { return String(safeGet(r, hm, '要確認')).trim() === '◯' && !String(safeGet(r, hm, '確認者')).trim(); }

// 最近の変更（配信用）。編集者のメールと理由は配信しない（誰でも読めるため）
// list: 資料タブの一覧、byKey[表ID][名前]: 項目ごとの印（mTagChg_ で各項目に付ける）
var MRECENT_CACHE_ = null;
function mRecent_() {
  if (MRECENT_CACHE_) return MRECENT_CACHE_;
  var out = { list: [], byKey: {} };
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(); var h = mHistRead_(ss);
    var labelToId = {}; Object.keys(MASTER_TABLES).forEach(function (k) { labelToId[MASTER_TABLES[k].label] = k; });
    var since = new Date(Date.now() - MASTER_RECENT_DAYS * 864e5);
    for (var i = h.vals.length - 1; i >= 0 && out.list.length < 200; i--) {
      var r = h.vals[i]; var need = String(safeGet(r, h.hm, '要確認')).trim() === '◯';
      if (!need) continue; // 量・サイズ・無効以外（備考など）は出さない
      var t = labelToId[mNorm_(safeGet(r, h.hm, '表'))]; if (!t) continue;
      var dt = safeGet(r, h.hm, '日時'); var d = dt instanceof Date ? dt : new Date(String(dt).replace(/\//g, '-').replace(' ', 'T') + '+09:00');
      var pend = mPending_(r, h.hm);
      if (!pend && !(d >= since)) continue;
      var it = { t: t, table: MASTER_TABLES[t].label, name: mNorm_(safeGet(r, h.hm, '名前')), op: mNorm_(safeGet(r, h.hm, '操作')), field: mNorm_(safeGet(r, h.hm, '項目')),
        before: mNorm_(safeGet(r, h.hm, '変更前')).slice(0, 200), after: mNorm_(safeGet(r, h.hm, '変更後')).slice(0, 200),
        date: isNaN(d) ? mNorm_(dt) : Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd'), pending: pend };
      out.list.push(it);
      var bk = out.byKey[t] = out.byKey[t] || {}; (bk[it.name] = bk[it.name] || []).push(it);
    }
  } catch (e) { /* 履歴が読めなくても配信は止めない */ }
  MRECENT_CACHE_ = out; return out;
}
// 配信する項目に「最近の変更」の印を付ける（その行の今の名前と履歴の名前が同じもの）
function mTagChg_(obj, t, r, hm) {
  try {
    var conf = MASTER_TABLES[t]; if (!obj || !conf) return;
    var key = (conf.key || []).map(function (k) { return mNorm_(safeGet(r, hm, k)).trim(); }).filter(String).join(' ');
    var a = (mRecent_().byKey[t] || {})[key]; if (!a || !a.length) return;
    obj.chg = { n: a.length, pending: a.filter(function (x) { return x.pending; }).length, date: a[0].date,
      items: a.slice(0, 6).map(function (x) { return { field: x.field, before: x.before, after: x.after, date: x.date, pending: x.pending, op: x.op }; }) };
  } catch (e) { }
}
// 別の管理者が「確認した」を押す。ids は「マスタ変更履歴」の行番号
function masterConfirm_(ss, p) {
  var au = masterAuth_(ss, p); if (au.error) return au.error;
  var ids = (Array.isArray(p.ids) ? p.ids : []).map(Number).filter(function (x) { return x >= 2 && x === Math.floor(x); });
  if (!ids.length || ids.length > 200) return { status: "error", message: "確認する変更を選んでください" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { status: "error", code: "busy", message: "混み合っています。少し待ってからもう一度押してください" };
  try {
    var sh = ss.getSheetByName(MASTER_HIST_SHEET); if (!sh) return { status: "error", message: "変更履歴がありません" };
    var hm = mHistCols_(sh); var me = String(au.acc.email).toLowerCase(); var stamp = nowStr_();
    var done = 0, own = 0, skip = 0;
    ids.forEach(function (id) {
      if (id > sh.getLastRow()) { skip++; return; }
      var r = sh.getRange(id, 1, 1, sh.getLastColumn()).getValues()[0];
      if (!mPending_(r, hm)) { skip++; return; }
      if (String(safeGet(r, hm, '編集者')).trim().toLowerCase() === me) { own++; return; }
      sh.getRange(id, hm['確認者'] + 1).setValue(au.acc.email);
      sh.getRange(id, hm['確認日時'] + 1).setValue(stamp);
      done++;
    });
    return { status: "success", done: done, own: own, skipped: skip };
  } finally { lock.releaseLock(); }
}

function masterHistory_(ss, p) {
  var au = masterAuth_(ss, p); if (au.error) return au.error;
  var h = mHistRead_(ss); if (!h.vals.length) return { status: "success", items: [], pending: 0, me: au.acc.email };
  var label = p.t && MASTER_TABLES[p.t] ? MASTER_TABLES[p.t].label : '';
  var out = [], pend = 0;
  for (var i = h.vals.length - 1; i >= 0; i--) {
    var r = h.vals[i]; var isP = mPending_(r, h.hm); if (isP) pend++;
    if (out.length >= 300) continue;
    if (p.pending && !isP) continue;
    var it = {};
    MASTER_HIST_HEADERS.forEach(function (hd) { it[hd] = mNorm_(safeGet(r, h.hm, hd)); });
    if (label && it['表'] !== label) continue;
    if (p.row && String(it['行']) !== String(p.row)) continue;
    it._r = h.first + i; it._pending = isP;
    out.push(it);
  }
  return { status: "success", items: out, pending: pend, me: au.acc.email };
}

function masterSave_(ss, p) {
  var au = masterAuth_(ss, p); if (au.error) return au.error;
  var id = String(p.t || ''); var conf = MASTER_TABLES[id];
  if (!conf) return { status: "error", message: "編集できない表です" };
  var op = String(p.op || 'edit');
  if (['edit', 'add', 'off', 'on'].indexOf(op) === -1) return { status: "error", message: "不明な操作です" };
  if ((op === 'off' || op === 'on') && !conf.off) return { status: "error", message: "この表は無効にできません" };
  var reason = mClean_(p.reason).slice(0, 500);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { status: "error", code: "busy", message: "混み合っています。少し待ってから保存してください" };
  try {
    if (conf.book === 'adult') adultSnapCheck_(null, { force: true, noLock: true }); // 先にシートで直接直された分を記録
    var d = mReadSheet_(conf); var sh = d.sh; var headers = d.headers; var n = d.lastCol;
    var rowNo = Number(p.row) || 0; var cur = null;
    if (op !== 'add' || rowNo) {
      if (!(rowNo >= 2 && rowNo <= d.lastRow)) return { status: "error", code: "conflict", message: "その行が見つかりません。読み込み直してください" };
      cur = mRowNorm_(d.vals[rowNo - 1], n);
      if (op !== 'add' && mHash_(cur) !== String(p.h || '')) return { status: "error", code: "conflict", message: "この行は、開いたあとに別の人かシートで変更されています。最新の内容を読み込み直しました。もう一度確かめて保存してください", row: rowNo, v: cur, h: mHash_(cur) };
    }
    var before = op === 'add' ? mRowNorm_(null, n) : cur.slice();
    var after = before.slice();
    var changed = {}; // 列番号 → true
    var changes = Array.isArray(p.changes) ? p.changes : [];
    if (changes.length > 300) return { status: "error", message: "変更が多すぎます" };
    for (var i = 0; i < changes.length; i++) {
      var c = Number(changes[i].c), nm = String(changes[i].name || '').trim();
      if (!(c >= 0 && c < n) || c !== Math.floor(c)) return { status: "error", code: "columns", message: "列の位置が正しくありません。読み込み直してください" };
      if (headers[c] !== nm) return { status: "error", code: "columns", message: "シートの列の並びが変わりました（" + nm + "）。読み込み直してください" };
      if (nm === MASTER_OFF_COL || (conf.list && (nm === conf.list || nm === ''))) continue;
      var v = mClean_(changes[i].v);
      if (mIn_(nm, conf.num, conf.numRe) && mIsNum_(v)) v = String(Number(v)); // 数字の列は 0.10 → 0.1 のようにそろえる
      if (v !== after[c]) { after[c] = v; changed[c] = true; }
    }
    // セットの項目（同じ見出しの列が並ぶ）
    var listCols = [];
    if (conf.list) {
      // 最初の「含まれる項目名」から右の、見出しが同じか空の列（見出しの無い列にも項目が入っていることがある）
      var firstL = headers.indexOf(conf.list);
      if (firstL !== -1) headers.forEach(function (h, i) { if (i >= firstL && (h === conf.list || h === '')) listCols.push(i); });
      if (Array.isArray(p.items)) {
        var items = p.items.map(function (x) { return mClean_(x).slice(0, 200); }).filter(String);
        if (items.length > 150) return { status: "error", message: "項目が多すぎます（150まで）" };
        var need = items.length - listCols.length;
        if (need > 0) {
          if (!listCols.length) return { status: "error", message: "シートに「" + conf.list + "」の列がありません" };
          var lastList = listCols[listCols.length - 1];
          // 最後の項目列のすぐ右に列を足す（右にある「無効」などの列はずれるだけ）
          sh.insertColumnsAfter(lastList + 1, need);
          var hdr = []; for (var k = 0; k < need; k++) hdr.push(conf.list);
          sh.getRange(1, lastList + 2, 1, need).setValues([hdr]);
          for (var k2 = 0; k2 < need; k2++) { headers.splice(lastList + 1 + k2, 0, conf.list); before.splice(lastList + 1 + k2, 0, ''); after.splice(lastList + 1 + k2, 0, ''); listCols.push(lastList + 1 + k2); }
          // 足した列より右の列番号が1つずつずれるので、変更済みの印も付け直す
          var ch2 = {}; Object.keys(changed).forEach(function (c) { c = Number(c); ch2[c > lastList ? c + need : c] = true; }); changed = ch2;
          n += need;
        }
        listCols.forEach(function (col, j) { var nv = items[j] || ''; if (nv !== after[col]) { after[col] = nv; changed[col] = true; } });
      }
    }
    // 無効・有効
    var offCol = headers.indexOf(MASTER_OFF_COL);
    if (op === 'off' || op === 'on') {
      if (offCol === -1) {
        ensureColumn(sh, MASTER_OFF_COL);
        headers = mReadSheet_(conf).headers; offCol = headers.indexOf(MASTER_OFF_COL);
        while (before.length < headers.length) { before.push(''); after.push(''); }
        n = headers.length;
      }
      after[offCol] = op === 'off' ? '◯' : '';
      if (after[offCol] !== before[offCol]) changed[offCol] = true;
    }
    var changedCols = Object.keys(changed).map(Number).sort(function (a, b) { return a - b; });
    if (!changedCols.length) return { status: "error", code: "no_change", message: "変更がありません" };

    // 確かめる
    var hIdx = function (name) { return headers.indexOf(name); };
    var isNumCol = function (name) { return mIn_(name, conf.num, conf.numRe); };
    var isSafety = function (name) { return mIn_(name, conf.safety, conf.safetyRe); };
    if (op === 'edit' || op === 'add') {
      var empty = (conf.need || []).filter(function (nm) { var i = hIdx(nm); return i !== -1 && !after[i]; });
      if (empty.length) return { status: "error", code: "invalid", message: "「" + empty.join('」「') + "」は空にできません" };
      var bad = [];
      headers.forEach(function (nm, i) {
        if (!isNumCol(nm) || !after[i]) return;
        if ((op === 'add' || changed[i]) && !mIsNum_(after[i])) bad.push(nm);
      });
      if (bad.length) return { status: "error", code: "invalid", message: "「" + bad.join('」「') + "」には0以上の数字だけを入れてください" };
      var badPair = (conf.pairs || []).filter(function (pr) {
        var a = hIdx(pr[0]), b = hIdx(pr[1]);
        return a !== -1 && b !== -1 && mIsNum_(after[a]) && mIsNum_(after[b]) && (changed[a] || changed[b]) && Number(after[a]) > Number(after[b]);
      });
      if (badPair.length) return { status: "error", code: "invalid", message: "「" + badPair[0][0] + "」が「" + badPair[0][1] + "」より大きくなっています" };
    }
    if (conf.uniq && op !== 'off') {
      var ui = hIdx(conf.uniq);
      if (ui !== -1 && after[ui] && (op === 'add' || op === 'on' || changed[ui])) {
        var oi = headers.indexOf(MASTER_OFF_COL);
        for (var r = 1; r < d.vals.length; r++) {
          if (r + 1 === rowNo && op !== 'add') continue;
          if (oi !== -1 && masterOff_(d.vals[r], { '無効': oi })) continue;
          if (String(mNorm_(d.vals[r][ui])).trim() === after[ui]) return { status: "error", code: "duplicate", message: "「" + conf.uniq + "」が「" + after[ui] + "」の行がすでにあります（" + (r + 1) + "行目）。名前を変えてください" };
        }
      }
    }
    var safetyChanged = changedCols.filter(function (i) { return isSafety(headers[i]); });
    if (safetyChanged.length && op === 'edit' && !reason) {
      return { status: "error", code: "reason_required", message: "量・サイズに関わる項目（" + safetyChanged.map(function (i) { return headers[i]; }).join('、') + "）を変えるときは、理由（根拠）を書いてください", fields: safetyChanged.map(function (i) { return headers[i]; }) };
    }
    if (op === 'add' && !reason && safetyChanged.length) {
      return { status: "error", code: "reason_required", message: "量・サイズを入れた行を追加するときは、理由（根拠）を書いてください" };
    }
    if (op === 'edit') {
      var big = changedCols.filter(function (i) {
        if (!isSafety(headers[i]) || !mIsNum_(before[i]) || !mIsNum_(after[i])) return false;
        var a = Number(before[i]), b = Number(after[i]);
        if (a === b) return false;
        if (a === 0 || b === 0) return true;
        return b / a >= 2 || b / a <= 0.5;
      });
      if (big.length && !p.confirmBig) return { status: "error", code: "big_change", message: "値が2倍以上か半分以下に変わる項目があります（" + big.map(function (i) { return headers[i] + ' ' + before[i] + '→' + after[i]; }).join('、') + "）。確認のうえ、もう一度保存してください", fields: big.map(function (i) { return headers[i]; }) };
    }

    // 書く
    var target = rowNo;
    if (op === 'add') {
      if (rowNo) { sh.insertRowAfter(rowNo); target = rowNo + 1; }
      else target = Math.max(sh.getLastRow(), 1) + 1;
      var out = after.map(function (v, i) { return mCellVal_(v, isNumCol(headers[i]) && mIsNum_(v)); });
      sh.getRange(target, 1, 1, n).setValues([out]);
    } else {
      changedCols.forEach(function (i) { sh.getRange(target, i + 1).setValue(mCellVal_(after[i], isNumCol(headers[i]) && mIsNum_(after[i]))); });
    }
    SpreadsheetApp.flush();

    // 履歴
    var keyName = (conf.key || []).map(function (k) { var i = hIdx(k); return i === -1 ? '' : after[i]; }).filter(String).join(' ');
    var opName = { edit: '修正', add: '追加', off: '無効にした', on: '有効に戻した' }[op];
    var hist = ensureSheetWithHeaders(ss, MASTER_HIST_SHEET, MASTER_HIST_HEADERS);
    var hmH = mHistCols_(hist); var stamp = nowStr_();
    var lines = changedCols.map(function (i) {
      return createRowData(hmH, { '日時': stamp, '編集者': au.acc.email, '表': conf.label, 'シート': conf.sheet, '行': target, '操作': opName, '名前': "'" + keyName, '項目': "'" + headers[i], '変更前': before[i] === '' ? '' : "'" + before[i], '変更後': after[i] === '' ? '' : "'" + after[i], '理由': reason ? "'" + reason : '', '要確認': (isSafety(headers[i]) || headers[i] === MASTER_OFF_COL) ? '◯' : '' });
    });
    if (lines.length) hist.getRange(hist.getLastRow() + 1, 1, lines.length, lines[0].length).setValues(lines);

    var now = mRowNorm_(sh.getRange(target, 1, 1, n).getValues()[0], n);
    if (conf.book === 'adult') { try { adultSnapSave_(sh.getDataRange().getValues()); } catch (x) { } } // アプリで直した分は控えに入れて二重に記録しない
    return { status: "success", row: target, v: now, h: mHash_(now), headers: headers, shifted: op === 'add' && !!rowNo };
  } finally { lock.releaseLock(); }
}


// ===================== シートを直接編集した分も「マスタ変更履歴」に残す =====================
// シンプルトリガー（このスプレッドシートを人が編集したときに自動で動く）。アプリからの保存（スクリプトの書き込み）では動かない。
// 成人データは別のスプレッドシートなので対象外。編集者のメールは Google が渡したときだけ入る（多くは空）。
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet(), sheetName = sh.getName(), t = '';
    Object.keys(MASTER_TABLES).forEach(function (k) { if (!MASTER_TABLES[k].book && MASTER_TABLES[k].sheet === sheetName) t = k; });
    if (!t) return;
    var conf = MASTER_TABLES[t];
    var r0 = e.range.getRow(), c0 = e.range.getColumn(), nr = e.range.getNumRows(), nc = e.range.getNumColumns();
    var lastCol = Math.max(sh.getLastColumn(), c0 + nc - 1);
    var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h == null ? '' : h).trim(); });
    var vals = e.range.getValues();
    var one = nr === 1 && nc === 1;
    var who = ''; try { who = e.user && e.user.getEmail ? e.user.getEmail() : ''; } catch (x) { }
    who = who || '（シートで直接・編集者不明）';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hist = ensureSheetWithHeaders(ss, MASTER_HIST_SHEET, MASTER_HIST_HEADERS); var hm = mHistCols_(hist); var stamp = nowStr_();
    var isSafety = function (name) { return mIn_(name, conf.safety, conf.safetyRe) || name === MASTER_OFF_COL; };
    var lines = [];
    if (nr * nc > 300) {
      lines.push(createRowData(hm, { '日時': stamp, '編集者': who, '表': conf.label, 'シート': sheetName, '行': r0, '操作': 'シートで修正', '名前': "'" + nr + '行×' + nc + '列をまとめて変更', '項目': "'" + (headers[c0 - 1] || '') + '〜', '変更前': '', '変更後': '', '理由': '', '要確認': '◯' }));
    } else {
      for (var i = 0; i < nr; i++) {
        var row = r0 + i;
        var rowVals = row === 1 ? null : sh.getRange(row, 1, 1, lastCol).getValues()[0];
        var key = row === 1 ? '（見出し）' : (conf.key || []).map(function (k) { var ci = headers.indexOf(k); return ci === -1 ? '' : mNorm_(rowVals[ci]).trim(); }).filter(String).join(' ');
        for (var j = 0; j < nc; j++) {
          var col = c0 + j, h = headers[col - 1] || '';
          var after = mNorm_(vals[i][j]);
          var before = one ? (e.oldValue == null ? '' : String(e.oldValue)) : '（複数セルの変更のため不明）';
          if (one && before === after) continue;
          var need = row === 1 || isSafety(h);
          lines.push(createRowData(hm, { '日時': stamp, '編集者': who, '表': conf.label, 'シート': sheetName, '行': row, '操作': row === 1 ? 'シートで見出しを変更' : 'シートで修正',
            '名前': "'" + (key || '（名前なし）'), '項目': "'" + (row === 1 ? (before || '列' + col) : h), '変更前': before === '' ? '' : "'" + before.slice(0, 3000), '変更後': after === '' ? '' : "'" + after.slice(0, 3000), '理由': '', '要確認': need ? '◯' : '' }));
        }
      }
    }
    if (lines.length) hist.getRange(hist.getLastRow() + 1, 1, lines.length, lines[0].length).setValues(lines);
  } catch (err) { /* 記録に失敗しても編集は止めない */ }
}

// ===================== 成人データ（別ブック）のシート直接編集を記録する =====================
// 別のスプレッドシートなので onEdit では気づけない。小児のブックに「控え」（隠しシート）を持ち、
// マスタを配るとき（2分に1回まで）とアプリで成人データを保存する前に、今のシートと控えを比べて違いを「マスタ変更履歴」に残す。
// 日時は気づいた時刻、編集者は不明。アプリで保存した分は保存後に控えを更新するので二重には残らない。
// 控えが無いとき（初回）は控えを作るだけで記録しない。ユーザー決定 2027/1/2: 成人と小児は機能をそろえる。
var ADULT_SNAP_SHEET = '_成人データの控え';
function adultSnapSave_(vals) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(ADULT_SNAP_SHEET);
  if (!sh) { sh = ss.insertSheet(ADULT_SNAP_SHEET); try { sh.hideSheet(); } catch (e) { } }
  var rows = vals.map(function (r) { return r.map(function (v) { var x = mNorm_(v); return x === '' ? '' : "'" + x; }); });
  var w = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 1);
  rows = rows.map(function (r) { while (r.length < w) r.push(''); return r; });
  sh.clearContents();
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  if (rows.length) sh.getRange(1, 1, rows.length, w).setValues(rows);
}
function adultSnapCheck_(vals, opts) {
  opts = opts || {};
  try {
    var cache = CacheService.getScriptCache();
    if (!opts.force && cache.get('adult_snap_t')) return;
    var lock = null;
    if (!opts.noLock) { lock = LockService.getScriptLock(); if (!lock.tryLock(3000)) return; }
    try {
      cache.put('adult_snap_t', '1', 120);
      if (!vals) { var ash = SpreadsheetApp.openById(ADULT_SHEET_ID).getSheetByName('成人データ'); if (!ash) return; vals = ash.getDataRange().getValues(); }
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var snapSh = ss.getSheetByName(ADULT_SNAP_SHEET);
      if (!snapSh || snapSh.getLastRow() < 1) { adultSnapSave_(vals); return; }
      var old = snapSh.getDataRange().getValues().map(function (r) { return r.map(mNorm_); });
      var cur = vals.map(function (r) { return r.map(mNorm_); });
      var lines = adultSnapDiff_(old, cur);
      if (lines.length) {
        var conf = MASTER_TABLES.A, hist = ensureSheetWithHeaders(ss, MASTER_HIST_SHEET, MASTER_HIST_HEADERS), hm = mHistCols_(hist), stamp = nowStr_();
        var who = '（シートで直接・編集者不明）', why = '（成人データのシートで直接直された分。日時は気づいた時刻）';
        var out;
        if (lines.length > 300) {
          out = [createRowData(hm, { '日時': stamp, '編集者': who, '表': conf.label, 'シート': conf.sheet, '行': '', '操作': 'シートで修正', '名前': "'" + lines.length + 'か所をまとめて変更', '項目': '', '変更前': '', '変更後': '', '理由': "'" + why, '要確認': '◯' })];
        } else {
          out = lines.map(function (l) {
            return createRowData(hm, { '日時': stamp, '編集者': who, '表': conf.label, 'シート': conf.sheet, '行': l.row, '操作': l.op, '名前': "'" + (l.name || '（名前なし）'), '項目': l.field ? "'" + l.field : '',
              '変更前': l.before === '' ? '' : "'" + String(l.before).slice(0, 3000), '変更後': l.after === '' ? '' : "'" + String(l.after).slice(0, 3000), '理由': "'" + why, '要確認': l.need ? '◯' : '' });
          });
        }
        hist.getRange(hist.getLastRow() + 1, 1, out.length, out[0].length).setValues(out);
      }
      if (lines.length || old.length !== cur.length) adultSnapSave_(vals);
    } finally { if (lock) lock.releaseLock(); }
  } catch (e) { /* 記録に失敗しても配信は止めない */ }
}
// 控え(old)と今(cur)の違い。行は「種別＋表示名」で対応づける（並べ替え・行の挿入でずれないように）
function adultSnapDiff_(old, cur) {
  var conf = MASTER_TABLES.A, lines = [];
  var isSafety = function (h) { return mIn_(h, conf.safety, conf.safetyRe) || h === MASTER_OFF_COL; };
  var ho = (old[0] || []).map(function (h) { return String(h).trim(); }), hc = (cur[0] || []).map(function (h) { return String(h).trim(); });
  var w = Math.max(ho.length, hc.length);
  for (var c = 0; c < w; c++) if ((ho[c] || '') !== (hc[c] || '')) lines.push({ row: 1, op: 'シートで見出しを変更', name: '（見出し）', field: ho[c] || ('列' + (c + 1)), before: ho[c] || '', after: hc[c] || '', need: true });
  var keyOf = function (h, r) { var k = h.indexOf('種別'), n = h.indexOf('表示名'); return (k === -1 ? '' : String(r[k] || '').trim()) + '|' + (n === -1 ? '' : String(r[n] || '').trim()); };
  var mapRows = function (h, rows) { var m = {}, order = []; for (var i = 1; i < rows.length; i++) { var k = keyOf(h, rows[i]); if (k === '|' && !rows[i].join('')) continue; var kk = k, j = 2; while (m[kk]) kk = k + '#' + (j++); m[kk] = { row: i + 1, v: rows[i] }; order.push(kk); } return { m: m, order: order }; };
  var mo = mapRows(ho, old), mc = mapRows(hc, cur);
  var nameOf = function (k) { return k.split('#')[0].split('|')[1]; };
  mc.order.forEach(function (k) {
    var a = mc.m[k], b = mo.m[k];
    if (!b) { lines.push({ row: a.row, op: 'シートで追加', name: nameOf(k), field: '', before: '', after: a.v.filter(String).join(' / ').slice(0, 500), need: true }); return; }
    for (var c = 0; c < hc.length; c++) {
      var h = hc[c]; if (!h) continue; var oc = ho.indexOf(h);
      var bv = oc === -1 ? '' : String(b.v[oc] == null ? '' : b.v[oc]), av = String(a.v[c] == null ? '' : a.v[c]);
      if (bv !== av) lines.push({ row: a.row, op: 'シートで修正', name: nameOf(k), field: h, before: bv, after: av, need: isSafety(h) });
    }
  });
  mo.order.forEach(function (k) { if (!mc.m[k]) lines.push({ row: '', op: 'シートで削除', name: nameOf(k), field: '', before: mo.m[k].v.filter(String).join(' / ').slice(0, 500), after: '', need: true }); });
  return lines;
}

// ===================== 項目ごとの意見・根拠の投稿 =====================
// ポケットの薬剤・物品・セットを開くと「意見・根拠を送る」。ログインした人だけ送れる（誰が送ったかはシートに残る）。
// 「マスタへの意見」シートに1行。投稿の内容はポケットには出さない。管理者が master.html で中身を確かめ、
// 必要ならその項目を編集してマスタに反映し、状態を「反映した」にする（ポケットには件数と最後に反映した日だけ出す）。
// 患者情報を書かない注意を画面に出す。ユーザー決定 2027/1/2: 公開ではなく、精査してマスタに反映するかを決める。
var POST_SHEET = 'マスタへの意見';
var POST_HEADERS = ['日時', '投稿者', '所属', '職種', '表', '名前', '種類', '内容', '出典URL', '状態', '管理者メモ', '対応者', '対応日時'];
var POST_KINDS = ['意見', '根拠・文献', 'ガイドライン', '誤りの指摘', '質問'];
var POST_STATES = ['確認中', '検討中', '反映した', '反映しない', '非表示'];
var POST_OLD_STATES = { '公開': '反映しない', '採用': '反映した', '不採用': '反映しない' };
var POST_TABLES = ['S', 'C', 'E', 'SET', 'A'];
var MPOSTS_CACHE_ = null;
function postState_(s) { s = String(s == null ? '' : s).trim(); return POST_OLD_STATES[s] || s || '確認中'; }
function mPosts_() {
  if (MPOSTS_CACHE_) return MPOSTS_CACHE_;
  var out = { byKey: {}, openTotal: 0 };
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(POST_SHEET);
    if (sh && sh.getLastRow() >= 2) {
      var hm = getHeaderMap(sh), n = Math.min(sh.getLastRow() - 1, 3000);
      var vals = sh.getRange(sh.getLastRow() - n + 1, 1, n, sh.getLastColumn()).getValues();
      for (var i = vals.length - 1; i >= 0; i--) {
        var r = vals[i], st = postState_(safeGet(r, hm, '状態'));
        if (st === '反映しない' || st === '非表示') continue;
        var k = mNorm_(safeGet(r, hm, '表')) + '|' + mNorm_(safeGet(r, hm, '名前'));
        var b = out.byKey[k] = out.byKey[k] || { open: 0, done: 0, doneDate: '' };
        if (st === '確認中' || st === '検討中') { b.open++; out.openTotal++; continue; }
        if (st === '反映した') {
          b.done++;
          if (!b.doneDate) { var dt = safeGet(r, hm, '対応日時') || safeGet(r, hm, '日時'); b.doneDate = dt instanceof Date ? Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy/MM/dd') : mNorm_(dt).slice(0, 10); }
        }
      }
    }
  } catch (e) { }
  MPOSTS_CACHE_ = out; return out;
}
// 表ID と表示名（薬剤=表示名か商品名、物品=大項目、セット=セット名、成人=表示名）で照合
function mTagPosts_(obj, t) {
  try {
    if (!obj) return;
    var nm = t === 'E' ? obj.name : (t === 'SET' ? obj.name : (obj.btnName || obj.name));
    var b = mPosts_().byKey[t + '|' + nm]; if (b) obj.posts = b;
  } catch (e) { }
}
function postCell_(s) { s = String(s == null ? '' : s); return s === '' ? '' : "'" + s; }
function itemPost_(ss, p) {
  if (!authEnabled_()) return { status: "error", code: "auth_disabled", message: "アカウントの仕組みが止まっています" };
  var acc = verifyAccount_(p.idToken);
  if (!acc) return { status: "error", code: "login_required", message: "意見・根拠を送るにはログインが必要です" };
  if (!acc.emailVerified) return { status: "error", code: "email_unverified", message: "メールアドレスの確認が済んでいません" };
  var t = String(p.t || ''), name = mClean_(p.name).slice(0, 200), kind = String(p.kind || ''), text = mClean_(p.text), url = mClean_(p.url);
  if (POST_TABLES.indexOf(t) === -1 || !name) return { status: "error", message: "どの項目への投稿か分かりません" };
  if (POST_KINDS.indexOf(kind) === -1) return { status: "error", message: "種類を選んでください" };
  if (!text || text.length > 1000) return { status: "error", message: "内容は1〜1000字で書いてください" };
  if (url && (!/^https:\/\/[^\s]+$/.test(url) || url.length > 500)) return { status: "error", message: "出典のURLは https:// で始まるものを入れてください" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { status: "error", code: "busy", message: "混み合っています。少し待ってから送ってください" };
  try {
    var sh = ensureSheetWithHeaders(ss, POST_SHEET, POST_HEADERS); var hm = getHeaderMap(sh);
    // 1人1日10件、全体で1日100件まで
    var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd'), mine = 0, all = 0;
    if (sh.getLastRow() >= 2) {
      var n = Math.min(sh.getLastRow() - 1, 500), vals = sh.getRange(sh.getLastRow() - n + 1, 1, n, sh.getLastColumn()).getValues();
      vals.forEach(function (r) { var d = safeGet(r, hm, '日時'); d = d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd') : String(d).slice(0, 10); if (d !== today) return; all++; if (String(safeGet(r, hm, '投稿者')).toLowerCase() === String(acc.email).toLowerCase()) mine++; });
    }
    if (mine >= 10 || all >= 100) return { status: "error", code: "limit", message: "今日送れる件数に達しました。明日またお願いします" };
    var prof = accountProfile_(ss, acc.email);
    sh.appendRow(createRowData(hm, { '日時': nowStr_(), '投稿者': acc.email, '所属': postCell_(prof['所属']), '職種': postCell_(prof['職種']), '表': t, '名前': postCell_(name), '種類': kind, '内容': postCell_(text), '出典URL': postCell_(url), '状態': '確認中' }));
    try {
      var c = CacheService.getScriptCache(), ck = 'post_mail_' + today, nm = Number(c.get(ck) || 0);
      if (nm < 20) { c.put(ck, String(nm + 1), 21600); sendAdminEmail('マスタへの意見が届きました（' + kind + '）', (MASTER_TABLES[t] || {}).label + '「' + name + '」\n\n' + text.slice(0, 500) + '\n\nmaster.html の「意見・根拠」で中身を確かめ、マスタに反映するか決めてください。'); }
    } catch (e) { }
    return { status: "success" };
  } finally { lock.releaseLock(); }
}
// アカウントシートの所属・職種（列が無ければ空）
function accountProfile_(ss, email) {
  var out = {};
  try {
    var sh = ss.getSheetByName('アカウント'); if (!sh || sh.getLastRow() < 2) return out;
    var hm = getHeaderMap(sh), vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    for (var i = 0; i < vals.length; i++) if (String(safeGet(vals[i], hm, 'メールアドレス')).trim().toLowerCase() === String(email).toLowerCase()) { out['所属'] = mNorm_(safeGet(vals[i], hm, '所属')); out['職種'] = mNorm_(safeGet(vals[i], hm, '職種')); break; }
  } catch (e) { }
  return out;
}
function postList_(ss, p) {
  var au = masterAuth_(ss, p); if (au.error) return au.error;
  var sh = ss.getSheetByName(POST_SHEET); if (!sh || sh.getLastRow() < 2) return { status: "success", items: [], open: 0 };
  var hm = getHeaderMap(sh), n = Math.min(sh.getLastRow() - 1, 3000), first = sh.getLastRow() - n + 1;
  var vals = sh.getRange(first, 1, n, sh.getLastColumn()).getValues(), out = [], open = 0;
  for (var i = vals.length - 1; i >= 0; i--) {
    var it = {}; POST_HEADERS.forEach(function (h) { it[h] = mNorm_(safeGet(vals[i], hm, h)); });
    it['状態'] = postState_(it['状態']); var isOpen = it['状態'] === '確認中' || it['状態'] === '検討中'; if (isOpen) open++;
    if (p.open && !isOpen) continue;
    it._r = first + i; it.tableLabel = (MASTER_TABLES[it['表']] || {}).label || it['表'];
    if (out.length < 300) out.push(it);
  }
  return { status: "success", items: out, open: open };
}
function postUpdate_(ss, p) {
  var au = masterAuth_(ss, p); if (au.error) return au.error;
  var id = Number(p.id), st = String(p.state || ''), memo = mClean_(p.memo).slice(0, 500);
  if (POST_STATES.indexOf(st) === -1) return { status: "error", message: "状態を選んでください" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { status: "error", code: "busy", message: "混み合っています" };
  try {
    var sh = ss.getSheetByName(POST_SHEET); if (!sh || !(id >= 2 && id <= sh.getLastRow())) return { status: "error", message: "その投稿が見つかりません" };
    var hm = getHeaderMap(sh);
    sh.getRange(id, hm['状態'] + 1).setValue(st);
    sh.getRange(id, hm['管理者メモ'] + 1).setValue(postCell_(memo));
    sh.getRange(id, hm['対応者'] + 1).setValue(au.acc.email);
    sh.getRange(id, hm['対応日時'] + 1).setValue(nowStr_());
    return { status: "success" };
  } finally { lock.releaseLock(); }
}

// ===================== アカウントの管理（上位管理者が accounts.html から） =====================
// 「アカウント」シート（登録・状態）と「アカウント権限」シート（権限）をまとめて見せ、
// 承認（承認待ち→有効）・停止・再開・権限の変更・登録の削除（パスワードを忘れた人がもう一度登録できるように）をする。
// 操作は「アカウント操作履歴」に残す。最後の上位管理者を下げる・止めることはできない。
var ACC_LOG_SHEET = 'アカウント操作履歴';
function accAdminAuth_(ss, p) {
  if (!authEnabled_()) return { error: { status: "error", code: "auth_disabled", message: "アカウントの仕組みが止まっています" } };
  var me = verifyAccount_(p.idToken);
  if (!me) return { error: { status: "error", code: "login_required", message: "ログインが必要です" } };
  var role = accountRole_(ss, me.email);
  if (roleRank_(role) < 3) return { error: { status: "error", code: "forbidden", message: "アカウントを管理できるのは「上位管理者」だけです", role: role } };
  return { me: me, role: role };
}
function accRoleRows_(ss) {
  var sh = ensureAccountSheet_(ss); var hm = getHeaderMap(sh); var data = sh.getDataRange().getValues(); var out = {};
  for (var i = 1; i < data.length; i++) {
    var em = String(safeGet(data[i], hm, 'メールアドレス')).trim().toLowerCase(); if (!em || out[em]) continue;
    out[em] = { row: i + 1, raw: String(safeGet(data[i], hm, '権限')).trim(), on: String(safeGet(data[i], hm, '有効')).trim() === '◯', memo: String(safeGet(data[i], hm, 'メモ')) };
  }
  return { sh: sh, hm: hm, rows: out };
}
function accAdminList_(ss, p) {
  var au = accAdminAuth_(ss, p); if (au.error) return au.error;
  var a = accSheet_(ss); var hm = getHeaderMap(a); var data = a.getDataRange().getValues();
  var roles = accRoleRows_(ss).rows; var seen = {}; var list = [];
  for (var i = 1; i < data.length; i++) {
    var em = String(safeGet(data[i], hm, 'メールアドレス')).trim().toLowerCase(); if (!em) continue;
    seen[em] = true; var rr = roles[em];
    list.push({ email: em, name: String(safeGet(data[i], hm, 'ユーザー名')), dept: String(safeGet(data[i], hm, '所属')), job: String(safeGet(data[i], hm, '職種')), state: String(safeGet(data[i], hm, '状態')), registered: mNorm_(safeGet(data[i], hm, '登録日時')), lastLogin: mNorm_(safeGet(data[i], hm, '最終ログイン')),
      role: rr && rr.on ? normRole_(rr.raw) : '一般', roleRaw: rr ? rr.raw : '', roleOn: rr ? rr.on : false, memo: rr ? rr.memo : '' });
  }
  Object.keys(roles).forEach(function (em) {
    if (seen[em]) return; var rr = roles[em];
    list.push({ email: em, name: '', state: '未登録', registered: '', lastLogin: '', role: rr.on ? normRole_(rr.raw) : '一般', roleRaw: rr.raw, roleOn: rr.on, memo: rr.memo });
  });
  return { status: "success", me: au.me.email, roles: ROLE_NAMES.slice().reverse(), accounts: list };
}
function accLog_(ss, who, target, op, before, after) {
  var sh = ensureSheetWithHeaders(ss, ACC_LOG_SHEET, ['日時', '操作者', '対象', '操作', '変更前', '変更後']);
  sh.appendRow([nowStr_(), who, target, op, "'" + before, "'" + after]);
}
function accSupers_(ss, roleRows) {
  // 上位管理者として使える（権限が有効で、アカウントの状態が有効）人の数
  var a = accSheet_(ss); var hm = getHeaderMap(a); var data = a.getDataRange().getValues(); var active = {};
  for (var i = 1; i < data.length; i++) { var em = String(safeGet(data[i], hm, 'メールアドレス')).trim().toLowerCase(); if (em && String(safeGet(data[i], hm, '状態')) === '有効') active[em] = true; }
  return Object.keys(roleRows).filter(function (em) { var r = roleRows[em]; return r.on && normRole_(r.raw) === '上位管理者' && active[em]; });
}
function accAdminUpdate_(ss, p) {
  var au = accAdminAuth_(ss, p); if (au.error) return au.error;
  var email = String(p.email || '').trim().toLowerCase();
  if (!ACC_EMAIL_RE.test(email)) return { status: "error", message: "メールアドレスの形が正しくありません" };
  var op = String(p.op || '');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { status: "error", code: "busy", message: "混み合っています。少し待ってからお試しください" };
  try {
    var who = au.me.email; var self = email === who;
    var rr = accRoleRows_(ss); var cur = rr.rows[email];
    var curRole = cur && cur.on ? normRole_(cur.raw) : '一般';
    var supers = accSupers_(ss, rr.rows);
    var lastSuper = supers.length <= 1 && supers.indexOf(email) !== -1;
    var a = accFind_(ss, email);
    var cache = CacheService.getScriptCache();
    if (op === 'role') {
      var role = String(p.role || '');
      if (ROLE_NAMES.indexOf(role) === -1) return { status: "error", message: "権限の名前が正しくありません" };
      if (role === curRole && cur && cur.on && cur.raw === role) return { status: "error", code: "no_change", message: "変更がありません" };
      if (lastSuper && role !== '上位管理者') return { status: "error", code: "last_super", message: "上位管理者が1人だけなので、この人の権限は下げられません。先に別の人を上位管理者にしてください" };
      if (cur) {
        rr.sh.getRange(cur.row, rr.hm['権限'] + 1).setValue(role);
        rr.sh.getRange(cur.row, rr.hm['有効'] + 1).setValue('◯');
      } else {
        rr.sh.appendRow(createRowData(rr.hm, { 'メールアドレス': email, '権限': role, '有効': '◯', 'メモ': "'" + nowStr_().slice(0, 10) + ' アプリで設定' }));
      }
      accLog_(ss, who, email, '権限の変更', (cur ? (cur.raw || '（空）') + (cur.on ? '' : '・無効') : '（なし）'), role);
      return { status: "success" };
    }
    if (op === 'approve' || op === 'stop' || op === 'resume') {
      if (!a.v) return { status: "error", message: "このメールアドレスの登録が見つかりません" };
      var st = String(safeGet(a.v, a.hm, '状態'));
      var next = op === 'stop' ? '停止' : '有効';
      if (op === 'approve' && st !== '承認待ち' && st !== '確認待ち') return { status: "error", message: "承認待ちではありません（今の状態: " + st + "）" };
      if (op === 'resume' && st !== '停止') return { status: "error", message: "停止中ではありません（今の状態: " + st + "）" };
      if (op === 'stop') {
        if (self) return { status: "error", message: "自分のアカウントは止められません" };
        if (lastSuper) return { status: "error", code: "last_super", message: "最後の上位管理者は止められません" };
        if (st === '停止') return { status: "error", code: "no_change", message: "すでに停止中です" };
        // 止めたら今のログインも使えなくする
        accSet_(a, 'トークン版', Number(safeGet(a.v, a.hm, 'トークン版') || 1) + 1);
      }
      accSet_(a, '状態', next);
      if (op !== 'stop') { accSet_(a, '失敗回数', 0); accSet_(a, 'ロック解除', ''); }
      cache.remove('accv_' + accId_(email));
      accLog_(ss, who, email, { approve: '承認', stop: '停止', resume: '再開' }[op], st, next);
      return { status: "success" };
    }
    if (op === 'delete') {
      if (!a.v) return { status: "error", message: "このメールアドレスの登録が見つかりません" };
      if (self) return { status: "error", message: "自分の登録は消せません" };
      if (lastSuper) return { status: "error", code: "last_super", message: "最後の上位管理者の登録は消せません" };
      var st2 = String(safeGet(a.v, a.hm, '状態'));
      a.sh.deleteRow(a.row);
      cache.remove('accv_' + accId_(email));
      accLog_(ss, who, email, '登録の削除', st2, '（削除。権限の行は残す）');
      return { status: "success" };
    }
    return { status: "error", message: "不明な操作です" };
  } finally { lock.releaseLock(); }
}

// メール送信の許可を出す・確かめる（エディタでこの関数を選んで「実行」）。メールは送らない。
// 許可の画面が出たら「メールの送信」にチェックを入れて「許可」。実行ログに残りの送信数が出れば許可済み
function allowMail() {
  Logger.log('メールを送れる残り数（今日）: ' + MailApp.getRemainingDailyQuota());
  CacheService.getScriptCache().remove('mail_ready');
}
