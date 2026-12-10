/* =====================================================================
   Reflection Session（2026-12-17）用 Apps Script
   - このコードは、スプシ「20261217_PM Reflection work」の
     「拡張機能 → Apps Script」に貼り付けて使います。
   - 合言葉はここに書きません。「プロジェクトの設定 → スクリプト プロパティ」に
     ADMIN_PASS という名前で入れます（手順書を参照）。
   ===================================================================== */

var APP_VERSION = 'v0.6（第4段階）';

/* 議論メモ・TEC計画・個人カードの欄 */
var TEXT_FIELDS = {
  memo: ['memo'],
  plan: ['cont_what', 'cont_how', 'exp_who', 'exp_what', 'exp_how', 'start_what', 'start_how', 'support'],
  card: ['what', 'when']
};

/* ステップは A〜G の7つ（中では 1〜7 の番号で持つ） */
var STEP_MAX = 7;
var STEP_LETTERS = 'ABCDEFG';

/* 👍 は、問い1〜3の中から2つまで、問い6の中から別に2つまで */
var LIKE_MAX = 2;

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
  card: '個人カード',
  times: '時間'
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
      case 'board':   return json_(board_(p.user));
      case 'wall':    return json_(wall_(p.who === '1'));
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
      case 'like':      return json_(like_(b));
      case 'dash':      return json_(dash_(b));
      case 'timer':     return json_(timer_(b));
      case 'setRep':    return json_(setRep_(b));
      case 'setDiscussion': return json_(setDiscussion_(b));
      case 'saveText':  return json_(saveText_(b));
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
    viewKeyIsSet: !!PropertiesService.getScriptProperties().getProperty('VIEW_KEY'),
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
    discussionText: String(r.discussion_text || ''),
    discussionEn: String(r.discussion_en || ''),
    discussionKm: String(r.discussion_km || ''),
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
      id: a.cid, tec: a.tec, qid: a.qid, lang: a.lang,
      orig: a.text_original, en: a.text_en, km: a.text_km,
      tr: a.translate_status, mine: !!user && a.user_id === user
    };
    if (a.qid === 'Q4' || a.qid === 'Q5') {
      var p = pairs[a.user_id];
      if (!p) {
        p = pairs[a.user_id] = { id: 'P' + a.cid, tec: a.tec, qid: 'Q45', mine: item.mine };
        out.push(p);
      }
      p[a.qid === 'Q4' ? 'q4' : 'q5'] = item;
    } else {
      out.push(item);
    }
  });
  /* 並び順：TECや書いた順にかたよらないよう、IDの順（ばらばら）に並べる */
  out.sort(function (x, y) { return String(x.id) < String(y.id) ? -1 : 1; });
  /* 自分が 👍 した回答（数や、誰が付けたかは返さない） */
  return { ok: true, answers: out, myLikes: user ? myLikes_(user) : [] };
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

/* ステップを切り替える（Kinだけ）。タイマーは止めて消す（始めるのはKinが押したとき） */
function setStep_(b) {
  if (!isAdmin_(b.pass)) return deny_();
  var step = Math.max(1, Math.min(STEP_MAX, Number(b.step) || 1));
  return withLock_(function () {
    writeState_({ current_step: step, timer_end_at: 0, paused: false, remaining_ms: 0 });
    return { ok: true, step: step, state: state_() };
  });
}

/* タイマーの操作（Kinだけ）: start（minutes 分で始める）/ add（±ミリ秒）/ pause / resume / stop */
function timer_(b) {
  if (!isAdmin_(b.pass)) return deny_();
  return withLock_(function () {
    CacheService.getScriptCache().remove('state');
    var s = state_(), now = Date.now(), p = {};
    if (b.op === 'add') {
      var ms = Number(b.ms) || 0;
      if (s.paused) p.remaining_ms = Math.max(0, s.remainingMs + ms);
      else if (s.timerEndAt || ms > 0) p.timer_end_at = Math.max(now, Math.max(now, s.timerEndAt) + ms);
    } else if (b.op === 'pause') {
      if (!s.paused && s.timerEndAt) {
        p = { paused: true, remaining_ms: Math.max(0, s.timerEndAt - now), timer_end_at: 0 };
      }
    } else if (b.op === 'resume') {
      if (s.paused) p = { paused: false, timer_end_at: now + s.remainingMs, remaining_ms: 0 };
    } else if (b.op === 'start') {
      var min = Math.max(0, Math.min(180, Number(b.minutes) || 0));
      p = { paused: false, remaining_ms: 0, timer_end_at: min > 0 ? now + min * 60000 : 0 };
    } else if (b.op === 'stop') {
      p = { paused: false, remaining_ms: 0, timer_end_at: 0 };
    } else {
      return { ok: false, error: 'unknown op' };
    }
    writeState_(p);
    return { ok: true, state: state_() };
  });
}

/* 👍 を付ける・外す（参加者）。on が true なら付ける */
function like_(b) {
  if (!findParticipant_(b.user)) return { ok: false, error: 'unknown user' };
  var target = String(b.target || '');
  var cards = cardsById_();
  var card = cards[target];
  if (!card) return { ok: false, error: 'no card' };
  var g = likeGroup_(card.qid);
  if (!g) return { ok: false, error: 'not likeable' };
  if (card.user_id === String(b.user)) return { ok: false, error: 'own answer' };
  return withLock_(function () {
    CacheService.getScriptCache().remove('likes');
    var mine = myLikes_(b.user), on = !!b.on, has = mine.indexOf(target) >= 0;
    if (on && !has) {
      var n = mine.filter(function (id) { return cards[id] && likeGroup_(cards[id].qid) === g; }).length;
      if (n >= LIKE_MAX) return { ok: false, error: 'limit', myLikes: mine };
    }
    if (on !== has) {
      sheet_(TAB.likes).appendRow([new Date(), String(b.user), target, on]);
      CacheService.getScriptCache().remove('likes');
    }
    return { ok: true, myLikes: myLikes_(b.user) };
  });
}

/* 代表者を変える（Kinだけ）。同じTECのほかの人は代表から外す */
function setRep_(b) {
  if (!isAdmin_(b.pass)) return deny_();
  var person = findParticipant_(b.user);
  if (!person) return { ok: false, error: 'unknown user' };
  return withLock_(function () {
    var sh = sheet_(TAB.roster);
    var values = sh.getDataRange().getValues();
    var head = values[0].map(function (h) { return String(h).trim(); });
    var cId = head.indexOf('user_id'), cTec = head.indexOf('tec'), cRep = head.indexOf('is_rep');
    for (var i = 1; i < values.length; i++) {
      if (values[i][cTec] !== person.tec) continue;
      var want = String(values[i][cId]) === person.user_id;
      if (truthy_(values[i][cRep]) !== want) sh.getRange(i + 1, cRep + 1).setValue(want);
    }
    CacheService.getScriptCache().remove('participants');
    return { ok: true };
  });
}

/* 議論の問いを決める（Kinだけ）。id は選んだ回答、text は画面に出す文 */
function setDiscussion_(b) {
  if (!isAdmin_(b.pass)) return deny_();
  var text = String(b.text || '').slice(0, 1000);
  var tr = translate_(text);   /* 参加者の画面に英語とクメール語で出すため */
  return withLock_(function () {
    writeState_({ discussion_qid: String(b.id || ''), discussion_text: text,
                  discussion_en: tr.en, discussion_km: tr.km });
    return { ok: true, state: state_() };
  });
}

/* ---------- 議論メモ・TEC計画・個人カード ---------- */

function textTab_(kind) { return { memo: TAB.memo, plan: TAB.plan, card: TAB.card }[kind]; }

/* 書いた文を保存する。memo と plan はTECの代表者だけ、card は本人。
   translate が true のときだけ翻訳する（「保存」ボタンや、ステップが進んだとき） */
function saveText_(b) {
  var person = findParticipant_(b.user);
  if (!person) return { ok: false, error: 'unknown user' };
  var kind = String(b.kind || ''), field = String(b.field || '');
  if (!TEXT_FIELDS[kind] || TEXT_FIELDS[kind].indexOf(field) < 0) return { ok: false, error: 'bad field' };
  var owner = person.user_id;
  if (kind !== 'card') {
    if (!person.is_rep) return { ok: false, error: 'not rep' };
    owner = person.tec;
  }
  var text = String(b.text || '').slice(0, 3000);
  var tr = b.translate ? translate_(text) : null;   /* 翻訳は鍵をかける前に */
  return withLock_(function () {
    var sh = sheet_(textTab_(kind));
    var values = sh.getDataRange().getValues();
    var row = 0, old = null;
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]) === String(owner) && String(values[i][1]) === field) { row = i + 1; old = values[i]; break; }
    }
    /* 列: owner, field, text, lang, text_en, text_km, text_ja, translate_status, updated_by, updated_at */
    var rec;
    if (tr) rec = [owner, field, text, tr.lang, tr.en, tr.km, tr.ja, tr.status, person.user_id, new Date()];
    else if (old) rec = [owner, field, text, old[3], old[4], old[5], old[6],
                         String(old[2]) === text ? old[7] : (text.trim() ? 'pending' : 'empty'), person.user_id, new Date()];
    else rec = [owner, field, text, '', '', '', '', text.trim() ? 'pending' : 'empty', person.user_id, new Date()];
    if (row) sh.getRange(row, 1, 1, rec.length).setValues([rec]);
    else sh.appendRow(rec);
    CacheService.getScriptCache().remove('texts');
    return { ok: true, translated: !!tr };
  });
}

/* 3つのタブをまとめて読む（3秒だけ覚えておく）
   { memo: {TEC: {memo: 項目}}, plan: {TEC: {欄: 項目}}, card: {user_id: {欄: 項目}} } */
function textsAll_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('texts');
  if (hit) return JSON.parse(hit);
  var out = {};
  ['memo', 'plan', 'card'].forEach(function (kind) {
    var m = out[kind] = {};
    rows_(textTab_(kind)).forEach(function (r) {
      if (!r.owner || !r.field) return;
      var o = m[String(r.owner)] = m[String(r.owner)] || {};
      o[String(r.field)] = {
        text: String(r.text || ''), lang: r.lang || '', en: String(r.text_en || ''),
        km: String(r.text_km || ''), ja: String(r.text_ja || ''), st: r.translate_status || '',
        at: time_(r.updated_at)
      };
    });
  });
  try { cache.put('texts', JSON.stringify(out), 3); } catch (e) {}
  return out;
}

/* D・E・F の画面に出すもの（名前は出さない） */
function board_(user) {
  var person = findParticipant_(user);
  if (!person) return { ok: false, error: 'unknown user' };
  var tec = person.tec, texts = textsAll_();
  var all = latestAnswers_().filter(function (a) { return String(a.text_original).trim(); });
  function item(a) { return { id: a.cid, qid: a.qid, tec: a.tec, orig: a.text_original, en: a.text_en, km: a.text_km, lang: a.lang }; }
  var count = {};
  likesLatest_().forEach(function (l) { count[l.answer_id] = (count[l.answer_id] || 0) + 1; });
  var mine = myLikes_(user);
  var popular = all.filter(function (a) { return likeGroup_(a.qid) === 'C' && count[a.cid]; })
    .sort(function (x, y) { return count[y.cid] - count[x.cid]; }).slice(0, 5).map(item);
  return {
    ok: true, tec: tec, isRep: person.is_rep,
    memo: (texts.memo[tec] || {}), plan: (texts.plan[tec] || {}), card: (texts.card[person.user_id] || {}),
    material: {
      ourQ13: all.filter(function (a) { return a.tec === tec && /^Q[123]$/.test(a.qid); }).map(item),
      ourQ45: all.filter(function (a) { return a.tec === tec && (a.qid === 'Q4' || a.qid === 'Q5'); }).map(item),
      popular: popular,
      myQ45: all.filter(function (a) { return a.user_id === person.user_id && (a.qid === 'Q4' || a.qid === 'Q5'); }).map(item),
      myLiked: all.filter(function (a) { return mine.indexOf(a.cid) >= 0; }).map(item)
    }
  };
}

/* C・G と投影画面に出すもの（合言葉なし。5秒ごとに読まれるので3秒だけ覚えておく）
   - popular：問い1〜3で 👍 の多い回答（多い順、最大10）。名前は who=1（投影画面）のときだけ
   - cards：個人カード（チェックアウトなので名前つき） */
function wall_(who) {
  var cache = CacheService.getScriptCache();
  var key = 'wall' + (who ? '1' : '0');
  var hit = cache.get(key);
  if (hit) { var o = JSON.parse(hit); o.state = state_(); return o; }
  var people = participants_(), byId = {};
  people.forEach(function (p) { byId[p.user_id] = p; });
  var count = {};
  likesLatest_().forEach(function (l) { count[l.answer_id] = (count[l.answer_id] || 0) + 1; });
  var popular = latestAnswers_()
    .filter(function (a) { return likeGroup_(a.qid) === 'C' && count[a.cid] && String(a.text_original).trim(); })
    .sort(function (x, y) { return count[y.cid] - count[x.cid]; })
    .slice(0, 10)
    .map(function (a) {
      var o = { id: a.cid, qid: a.qid, tec: a.tec, orig: a.text_original, en: a.text_en, km: a.text_km, lang: a.lang, n: count[a.cid] };
      if (who) { var p = byId[a.user_id] || {}; o.name = p.name_en || ''; o.nameKm = p.name_km || ''; }
      return o;
    });
  var tx = textsAll_().card || {};
  var cards = [];
  people.forEach(function (p) {
    var c = tx[p.user_id];
    if (!c) return;
    var w = c.what || {}, n = c.when || {};
    if (!String(w.text || '').trim() && !String(n.text || '').trim()) return;
    cards.push({ user: p.user_id, tec: p.tec, name: p.name_en, nameKm: p.name_km, what: c.what || null, when: c.when || null });
  });
  var out = { ok: true, popular: popular, cards: cards };
  try { cache.put(key, JSON.stringify(out), 3); } catch (e) {}
  out.state = state_();
  return out;
}

/* ---------- Kin画面・閲覧用リンク ---------- */

/* 集計（名前つき）。合言葉か、閲覧用の鍵（VIEW_KEY）が合っているときだけ返す */
function dash_(b) {
  var full = isAdmin_(b.pass);
  if (!full && !isViewKey_(b.key)) return deny_();
  var people = participants_();
  var draftKeys = {};
  rows_(TAB.drafts).forEach(function (r) {
    if (String(r.text || '').trim()) draftKeys[String(r.user_id) + '|' + r.qid] = true;
  });
  var sent = {};
  var cards = latestAnswers_().filter(function (a) { return String(a.text_original).trim(); });
  cards.forEach(function (a) { sent[a.user_id + '|' + a.qid] = true; });
  var likers = {};
  likesLatest_().forEach(function (l) { (likers[l.answer_id] = likers[l.answer_id] || []).push(l.user_id); });
  var qids = rows_(TAB.questions).map(function (r) { return r.qid; }).filter(String);
  return {
    ok: true, full: full, version: APP_VERSION, state: state_(), times: times_(), texts: textsAll_(),
    people: people.map(function (p) {
      var st = {};
      qids.forEach(function (q) {
        var k = p.user_id + '|' + q;
        st[q] = sent[k] ? 'sent' : (draftKeys[k] ? 'draft' : '');
      });
      return { id: p.user_id, en: p.name_en, km: p.name_km, tec: p.tec, rep: p.is_rep, status: st };
    }),
    cards: cards.map(function (a) {
      return {
        id: a.cid, user: a.user_id, tec: a.tec, qid: a.qid, lang: a.lang,
        orig: a.text_original, en: a.text_en, km: a.text_km, ja: a.text_ja,
        likers: likers[a.cid] || []
      };
    })
  };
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

function deny_() { return { ok: false, error: 'denied' }; }

function isViewKey_(key) {
  var real = PropertiesService.getScriptProperties().getProperty('VIEW_KEY');
  return !!real && String(key || '') === real;
}

/* 状態タブの2行目を、見出しの名前で書きかえる */
function writeState_(patch) {
  var sh = sheet_(TAB.state);
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  patch.updated_at = new Date();
  Object.keys(patch).forEach(function (k) {
    var i = head.indexOf(k);
    if (i >= 0) sh.getRange(2, i + 1).setValue(patch[k]);
  });
  CacheService.getScriptCache().remove('state');
}

/* 時間タブ：ステップごとの予定の分（A〜G でも 1〜7 でも書ける） */
function times_() {
  var t = {};
  rows_(TAB.times).forEach(function (r) {
    var k = String(r.step || '').trim().toUpperCase();
    var n = STEP_LETTERS.indexOf(k) >= 0 && k ? STEP_LETTERS.indexOf(k) + 1 : Number(k);
    if (n) t[n] = Number(r.minutes) || 0;
  });
  return t;
}

/* 👍 のまとまり：問い1〜3は C、問い6は S、ほかは付けられない */
function likeGroup_(qid) {
  if (qid === 'Q6') return 'S';
  if (qid === 'Q1' || qid === 'Q2' || qid === 'Q3') return 'C';
  return '';
}

/* いいねタブを読み、同じ人・同じ回答は最後の行だけにする。付いているものだけ返す */
function likesLatest_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('likes');
  if (hit) return JSON.parse(hit);
  var byKey = {}, order = [];
  rows_(TAB.likes).forEach(function (r) {
    if (!r.user_id || !r.answer_id) return;
    var k = String(r.user_id) + '|' + String(r.answer_id);
    if (!(k in byKey)) order.push(k);
    byKey[k] = truthy_(r.active);
  });
  var list = order.filter(function (k) { return byKey[k]; }).map(function (k) {
    var i = k.indexOf('|');
    return { user_id: k.slice(0, i), answer_id: k.slice(i + 1) };
  });
  try { cache.put('likes', JSON.stringify(list), 5); } catch (e) {}
  return list;
}

function myLikes_(user) {
  return likesLatest_().filter(function (l) { return l.user_id === String(user); })
    .map(function (l) { return l.answer_id; });
}

function cardsById_() {
  var m = {};
  latestAnswers_().forEach(function (a) { if (String(a.text_original).trim()) m[a.cid] = a; });
  return m;
}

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
    /* cid：その人のその問いで、最初に送ったときのID。書き直しても変わらないので、👍 の目印に使う */
    var cid = byKey[k] ? byKey[k].cid : String(r.answer_id);
    byKey[k] = {
      cid: cid,
      answer_id: String(r.answer_id), user_id: String(r.user_id), tec: r.tec, qid: r.qid,
      text_original: String(r.text_original || ''), lang: r.lang,
      text_en: String(r.text_en || ''), text_km: String(r.text_km || ''), text_ja: String(r.text_ja || ''),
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
