/* =====================================================================
   Reflection Session（2026-12-17）用 Apps Script
   - このコードは、スプシ「20261217_PM Reflection work」の
     「拡張機能 → Apps Script」に貼り付けて使います。
   - 合言葉はここに書きません。「プロジェクトの設定 → スクリプト プロパティ」に
     ADMIN_PASS という名前で入れます（手順書を参照）。
   - いまは第0段階です。「つながるか」を確かめるための最小限の中身です。
   ===================================================================== */

var APP_VERSION = 'v0.1（第0段階）';

/* タブの名前（スプシのタブ名と同じにします） */
var TAB = {
  roster: '名簿',
  questions: '問い',
  labels: '文言',
  state: '状態',
  drafts: '下書き',
  answers: '回答',
  likes: 'いいね',
  memo: '議論メモ',
  plan: 'TEC計画',
  card: '個人カード'
};

/* ---------- 入口（ブラウザから呼ばれる） ---------- */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    switch (p.action) {
      case 'boot':  return json_(boot_());
      case 'check': return json_(check_());
      case 'ping':
      default:      return json_({ ok: true, version: APP_VERSION });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  /* 書き込みは第1段階から作ります */
  return json_({ ok: false, error: 'not yet' });
}

/* ---------- 中身 ---------- */

/* 画面を開いたときに1回だけ読むもの：名簿（参加者だけ）、問い、文言 */
function boot_() {
  var testMode = isTestMode_();
  var roster = rows_(TAB.roster)
    .filter(function (r) { return truthy_(r.active) && r.role === 'participant'; })
    .map(function (r) {
      return { id: r.user_id, en: r.name_en, km: r.name_km, tec: r.tec };
    });
  var questions = rows_(TAB.questions)
    .filter(function (r) { return r.qid && (testMode || truthy_(r.native_checked)); })
    .map(function (r) {
      return {
        qid: r.qid, required: truthy_(r.required), like: truthy_(r.like),
        en: r.text_en, km: r.text_km, ja: r.text_ja,
        hintEn: r.hint_en, hintKm: r.hint_km
      };
    });
  var labels = {};
  rows_(TAB.labels).forEach(function (r) {
    if (r.key && (testMode || truthy_(r.native_checked))) {
      labels[r.key] = { ja: r.ja, en: r.en, km: r.km };
    }
  });
  return { ok: true, version: APP_VERSION, testMode: testMode,
           roster: roster, questions: questions, labels: labels };
}

/* 準備ができているかの確認（合言葉そのものは返しません） */
function check_() {
  var ss = SpreadsheetApp.getActive();
  var missing = [];
  Object.keys(TAB).forEach(function (k) {
    if (!ss.getSheetByName(TAB[k])) missing.push(TAB[k]);
  });
  return {
    ok: missing.length === 0,
    version: APP_VERSION,
    missingTabs: missing,
    adminPassIsSet: !!PropertiesService.getScriptProperties().getProperty('ADMIN_PASS'),
    testMode: isTestMode_()
  };
}

/* ---------- 共通の道具 ---------- */

/* スクリプト プロパティ TEST_MODE が true なら、ネイティブチェック前の文言も表示 */
function isTestMode_() {
  return truthy_(PropertiesService.getScriptProperties().getProperty('TEST_MODE'));
}

/* タブを「見出し名 → 値」の形の一覧にする */
function rows_(tabName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(tabName);
  if (!sh) throw new Error('タブがありません: ' + tabName);
  var values = sh.getDataRange().getValues();
  var head = values.shift() || [];
  return values.map(function (row) {
    var o = {};
    head.forEach(function (h, i) { if (h) o[String(h).trim()] = row[i]; });
    return o;
  });
}

function truthy_(v) {
  return v === true || String(v).toLowerCase() === 'true';
}

/* 返事にはいつもサーバーの時刻を付けます（タイマーの補正に使う） */
function json_(obj) {
  obj.serverNow = Date.now();
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* Apps Script の画面で「実行」して、準備ができているか確かめる用 */
function testSetup() {
  Logger.log(JSON.stringify(check_(), null, 2));
  var b = boot_();
  Logger.log('参加者: ' + b.roster.length + '名 / 問い: ' + b.questions.length +
             '件 / 文言: ' + Object.keys(b.labels).length + '件');
}
