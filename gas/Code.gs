/* =====================================================================
   Reflection Session（2026-12-17）用 Apps Script
   - このコードは、スプシ「20261217_PM Reflection work」の
     「拡張機能 → Apps Script」に貼り付けて使います。
   - 合言葉はここに書きません。「プロジェクトの設定 → スクリプト プロパティ」に
     ADMIN_PASS という名前で入れます（手順書を参照）。
   ===================================================================== */

var APP_VERSION = 'v0.2（第1段階）';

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
      case 'boot':    return json_(boot_());
      case 'check':   return json_(check_());
      case 'state':   return json_({ ok: true, state: state_() });
      case 'answers': return json_(answers_(p.user));
      case 'mine':    return json_(mine_(p.user));
      case 'ping':
      default:        return json_({ ok: true, version: APP_VERSION });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (b.action) {
      case 'saveDraft': return json_(saveDraft_(b));
      case 'submit':    return json_(submit_(b));
      case 'login':     return json_({ ok: isAdmin_(b.pass) });
      case 'setStep':   return json_(setStep_(b));
      default:          return json_({ ok: false, error: 'unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- 読み取り ---------- */

/* 画面を開いたときに1回だけ読むもの：名簿（参加者だけ）、問い、文言 */
function boot_() {
  var testMode = isTestMode_();
  var roster = participants_().map(function (r) {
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

/* いまのステップなど（全員が3秒ごとに読むので、2秒だけ覚えておく） */
function state_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('state');
  if (hit) return JSON.parse(hit);
  var r = rows_(TAB.state)[0] || {};
  var s = {
    step: Number(r.current_step) || 1,
    timerEndAt: Number(r.timer_end_at) || 0,
    paused: truthy_(r.paused),
    remainingMs: Number(r.remaining_ms) || 0,
    discussionQid: r.discussion_qid || '',
    discussionText: r.discussion_text || '',
    spotlight: r.spotlight || ''
  };
  cache.put('state', JSON.stringify(s), 2);
  return s;
}

/* 他者の回答（名前は出さない。TECだけ）。同じ人・同じ問いは、最後に送った文だけ */
function answers_(user) {
  var list = latestAnswers_();
  var out = [];
  var pairs = {};   /* Q4とQ5を1枚にまとめる */
  list.forEach(function (a) {
    if (!String(a.text_original || '').trim()) return;
    var item = {
      id: a.answer_id, tec: a.tec, qid: a.qid, lang: a.lang,
      orig: a.text_original, en: a.text_en, km: a.text_km,
      tr: a.translate_status, mine: !!user && a.user_id === user
    };
    if (a.qid === 'Q4' || a.qid === 'Q5') {
      var p = pairs[a.user_id];
      if (!p) {
        p = pairs[a.user_id] = { id: 'P' + a.answer_id, tec: a.tec, qid: 'Q45', mine: item.mine };
        out.push(p);
      }
      p[a.qid === 'Q4' ? 'q4' : 'q5'] = item;
    } else {
      out.push(item);
    }
  });
  /* 並び順：TECや書いた順にかたよらないよう、IDの順（ばらばら）に並べる */
  out.sort(function (x, y) { return String(x.id) < String(y.id) ? -1 : 1; });
  return { ok: true, answers: out };
}

/* 自分の下書きと送信済みの文（別の端末で開き直したときに戻すため） */
function mine_(user) {
  if (!findParticipant_(user)) return { ok: false, error: 'unknown user' };
  var drafts = {};
  rows_(TAB.drafts).forEach(function (r) {
    if (String(r.user_id) === String(user) && r.qid) drafts[r.qid] = { text: String(r.text || ''), at: time_(r.updated_at) };
  });
  var submitted = {};
  latestAnswers_().forEach(function (a) {
    if (a.user_id === user) submitted[a.qid] = String(a.text_original || '');
  });
  return { ok: true, drafts: drafts, submitted: submitted };
}

/* ---------- 書き込み ---------- */

/* 書きかけの文を保存（user_id と qid が同じ行を上書き） */
function saveDraft_(b) {
  if (!findParticipant_(b.user)) return { ok: false, error: 'unknown user' };
  if (!b.qid) return { ok: false, error: 'no qid' };
  var text = String(b.text || '').slice(0, 5000);
  return withLock_(function () {
    var sh = sheet_(TAB.drafts);
    var values = sh.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]) === String(b.user) && values[i][1] === b.qid) {
        sh.getRange(i + 1, 3, 1, 2).setValues([[text, new Date()]]);
        return { ok: true };
      }
    }
    sh.appendRow([b.user, b.qid, text, new Date()]);
    return { ok: true };
  });
}

/* 回答を送信（行を追加する。翻訳もここで行う） */
function submit_(b) {
  var person = findParticipant_(b.user);
  if (!person) return { ok: false, error: 'unknown user' };
  if (!b.qid) return { ok: false, error: 'no qid' };
  var id = String(b.id || Utilities.getUuid());
  var text = String(b.text || '').slice(0, 5000);

  /* 同じ送信が2回届いたら（電波が戻ったときの再送など）、2回目は何もしない */
  if (answerIdExists_(id)) return { ok: true, id: id, duplicate: true };

  /* 翻訳は時間がかかるので、鍵をかける前に行う */
  var tr = translate_(text);

  return withLock_(function () {
    if (answerIdExists_(id)) return { ok: true, id: id, duplicate: true };
    sheet_(TAB.answers).appendRow([
      id, new Date(), b.user, person.tec, b.qid, text, tr.lang,
      tr.en, tr.km, tr.ja, tr.status
    ]);
    /* 下書きも同じ文にそろえる */
    var sh = sheet_(TAB.drafts);
    var values = sh.getDataRange().getValues();
    var found = false;
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]) === String(b.user) && values[i][1] === b.qid) {
        sh.getRange(i + 1, 3, 1, 2).setValues([[text, new Date()]]);
        found = true; break;
      }
    }
    if (!found) sh.appendRow([b.user, b.qid, text, new Date()]);
    CacheService.getScriptCache().remove('answers');
    return { ok: true, id: id, translateStatus: tr.status };
  });
}

/* ステップを切り替える（Kinだけ。第2段階で本物のKin画面から使う） */
function setStep_(b) {
  if (!isAdmin_(b.pass)) return { ok: false, error: '合言葉がちがいます' };
  var step = Math.max(1, Math.min(8, Number(b.step) || 1));
  return withLock_(function () {
    var sh = sheet_(TAB.state);
    sh.getRange('A2').setValue(step);
    sh.getRange('H2').setValue(new Date());
    CacheService.getScriptCache().remove('state');
    return { ok: true, step: step };
  });
}

/* ---------- 翻訳 ---------- */

/* クメール文字が入っていればクメール語、なければ英語として、ほかの言語に訳す。
   失敗しても原文は残る（status に failed などが入る） */
function translate_(text) {
  var r = { lang: '', en: '', km: '', ja: '', status: 'empty' };
  if (!String(text).trim()) return r;
  r.lang = /[ក-៿]/.test(text) ? 'km' : 'en';
  var ok = 0, ng = 0;
  function tr(to) {
    try { var t = LanguageApp.translate(text, r.lang, to); ok++; return t; }
    catch (e) { ng++; return ''; }
  }
  if (r.lang === 'km') { r.km = text; r.en = tr('en'); }
  else { r.en = text; r.km = tr('km'); }
  r.ja = tr('ja');
  r.status = ng === 0 ? 'ok' : (ok === 0 ? 'failed' : 'partial');
  return r;
}

/* ---------- 共通の道具 ---------- */

function isAdmin_(pass) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASS');
  return !!real && String(pass || '') === real;
}

/* スクリプト プロパティ TEST_MODE が true なら、ネイティブチェック前の文言も表示 */
function isTestMode_() {
  return truthy_(PropertiesService.getScriptProperties().getProperty('TEST_MODE'));
}

/* 参加者（role が participant で active が TRUE の人）。1分だけ覚えておく */
function participants_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('participants');
  if (hit) return JSON.parse(hit);
  var list = rows_(TAB.roster)
    .filter(function (r) { return truthy_(r.active) && r.role === 'participant' && r.user_id; })
    .map(function (r) {
      return { user_id: String(r.user_id), name_en: r.name_en, name_km: r.name_km,
               tec: r.tec, is_rep: truthy_(r.is_rep) };
    });
  cache.put('participants', JSON.stringify(list), 60);
  return list;
}

function findParticipant_(user) {
  if (!user) return null;
  var list = participants_();
  for (var i = 0; i < list.length; i++) if (list[i].user_id === String(user)) return list[i];
  return null;
}

/* 回答タブを読み、同じ人・同じ問いは最後の行だけにする（5秒だけ覚えておく） */
function latestAnswers_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('answers');
  if (hit) return JSON.parse(hit);
  var byKey = {}, order = [];
  rows_(TAB.answers).forEach(function (r) {
    if (!r.answer_id || !r.user_id || !r.qid) return;
    var k = r.user_id + '|' + r.qid;
    if (!byKey[k]) order.push(k);
    byKey[k] = {
      answer_id: String(r.answer_id), user_id: String(r.user_id), tec: r.tec, qid: r.qid,
      text_original: String(r.text_original || ''), lang: r.lang,
      text_en: String(r.text_en || ''), text_km: String(r.text_km || ''),
      translate_status: r.translate_status
    };
  });
  var list = order.map(function (k) { return byKey[k]; });
  try { cache.put('answers', JSON.stringify(list), 5); } catch (e) { /* 大きすぎるときは覚えない */ }
  return list;
}

function answerIdExists_(id) {
  var sh = sheet_(TAB.answers);
  var last = sh.getLastRow();
  if (last < 2) return false;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return true;
  return false;
}

/* 同時に書いても上書きし合わないよう、順番待ちをする */
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); }
  finally { lock.releaseLock(); }
}

function sheet_(tabName) {
  var sh = SpreadsheetApp.getActive().getSheetByName(tabName);
  if (!sh) throw new Error('タブがありません: ' + tabName);
  return sh;
}

/* タブを「見出し名 → 値」の形の一覧にする */
function rows_(tabName) {
  var values = sheet_(tabName).getDataRange().getValues();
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

function time_(v) {
  return v instanceof Date ? v.getTime() : (Number(v) || 0);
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

/* 翻訳が使えるかを確かめる用（最初の1回、許可を求められます） */
function testTranslate() {
  Logger.log(JSON.stringify(translate_('Now I let students explain their wrong answers.')));
  Logger.log(JSON.stringify(translate_('ខ្ញុំនឹងសាកល្បងសំណួរឌីជីថលក្នុងថ្នាក់')));
}
