/* Reflection Session — 全画面で使う共通の道具 */
(function () {
  var CFG = window.RS_CONFIG || {};

  /* サーバーの時刻とのずれ（ミリ秒）。タイマーをそろえるのに使う */
  var clockOffset = 0;

  function withTimeout(promise, ms, ctrl) {
    var t = setTimeout(function () { try { ctrl.abort(); } catch (e) {} }, ms);
    return promise.finally(function () { clearTimeout(t); });
  }

  function remember(j, sentAt) {
    if (j && typeof j.serverNow === 'number') {
      var mid = sentAt + (Date.now() - sentAt) / 2;
      clockOffset = j.serverNow - mid;
    }
    return j;
  }

  /* 読み取り（GET） */
  function get(action, params) {
    if (!CFG.gas) return Promise.reject(new Error('config.js に Apps Script の URL がまだ入っていません'));
    var qs = 'action=' + encodeURIComponent(action);
    Object.keys(params || {}).forEach(function (k) {
      qs += '&' + encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
    });
    var ctrl = new AbortController();
    var sentAt = Date.now();
    var url = CFG.gas + (CFG.gas.indexOf('?') < 0 ? '?' : '&') + qs;
    return withTimeout(fetch(url, { signal: ctrl.signal }), 20000, ctrl)
      .then(function (r) { return r.json(); })
      .then(function (j) { return remember(j, sentAt); });
  }

  /* 書き込み（POST）。text/plain で送ると、ブラウザの事前確認なしで届きます */
  function post(action, body) {
    if (!CFG.gas) return Promise.reject(new Error('config.js に Apps Script の URL がまだ入っていません'));
    var ctrl = new AbortController();
    var sentAt = Date.now();
    var payload = Object.assign({ action: action }, body || {});
    return withTimeout(fetch(CFG.gas, {
      method: 'POST', signal: ctrl.signal,
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    }), 20000, ctrl)
      .then(function (r) { return r.json(); })
      .then(function (j) { return remember(j, sentAt); });
  }

  /* サーバーの時刻（補正済み） */
  function serverNow() { return Date.now() + clockOffset; }

  /* 端末に覚えさせる（使えない端末でも止まらないように） */
  var store = {
    get: function (k, d) { try { var v = localStorage.getItem('rs.' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set: function (k, v) { try { localStorage.setItem('rs.' + k, JSON.stringify(v)); } catch (e) {} },
    del: function (k) { try { localStorage.removeItem('rs.' + k); } catch (e) {} }
  };

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  window.RS = { cfg: CFG, get: get, post: post, serverNow: serverNow, store: store, esc: esc };
})();
