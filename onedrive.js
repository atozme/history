/* =========================================================
   원드라이브 연결
   - 마이크로소프트 로그인 (OAuth 2.0 + PKCE, 별도 서버 없음)
   - PersonalHistory/data 의 JSON 파일을 읽어서 아이폰에 저장(캐시)
   - 사진은 원드라이브가 만들어 주는 썸네일을 사용
   권한은 Files.ReadWrite. 이 파일은 읽기만 하고, 쓰기는 write.js가 다이어리·식단 파일에만 합니다.
   ========================================================= */
(function () {
  var CFG = window.PH_CONFIG || {};
  if (!CFG.CLIENT_ID) return;   // 아직 설정 전이면 연결 모듈을 켜지 않음

  var AUTH = 'https://login.microsoftonline.com/consumers/oauth2/v2.0/';
  var GRAPH = 'https://graph.microsoft.com/v1.0';
  var SCOPE = 'Files.ReadWrite offline_access';
  var REDIRECT = location.origin + location.pathname;
  var FILES = ['database.json', 'photo_index.json', 'weather_cache.json', 'holidays.json', 'people.json', 'people_extra.json', 'movie_stats_extra.json', 'sex_stats.json', 'words.json', 'geo.json', 'theaters_geo.json'];
  var LS = 'ph_auth';

  /* ── 로그인 ── */
  function b64url(buf) {
    return btoa(String.fromCharCode.apply(null, new Uint8Array(buf)))
      .replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  function randStr() { var a = new Uint8Array(32); crypto.getRandomValues(a); return b64url(a); }

  async function login() {
    var verifier = randStr(), state = randStr();
    var challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
    localStorage.setItem('ph_pkce', JSON.stringify({ v: verifier, s: state }));
    location.href = AUTH + 'authorize?' + new URLSearchParams({
      client_id: CFG.CLIENT_ID, response_type: 'code', redirect_uri: REDIRECT,
      response_mode: 'query', scope: SCOPE, state: state,
      code_challenge: challenge, code_challenge_method: 'S256'
    });
    await new Promise(function () {});   // 페이지가 넘어갈 때까지 대기
  }

  async function tokenRequest(params) {
    params.client_id = CFG.CLIENT_ID;
    params.scope = SCOPE;
    var r;
    try { r = await fetch(AUTH + 'token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams(params)
    }); } catch (e) { throw new Error('OFFLINE'); }
    var j = await r.json();
    if (!r.ok) throw new Error(j.error_description || j.error || '로그인 오류');
    var auth = { at: j.access_token, rt: j.refresh_token, exp: Date.now() + (j.expires_in - 120) * 1000 };
    localStorage.setItem(LS, JSON.stringify(auth));
    return auth;
  }

  // 로그인 후 돌아왔을 때 (?code=...) 처리
  async function finishLogin() {
    var q = new URLSearchParams(location.search);
    if (!q.get('code') && !q.get('error')) return;
    history.replaceState(null, '', REDIRECT);
    if (q.get('error')) throw new Error('로그인이 취소되었거나 실패했습니다: ' + (q.get('error_description') || q.get('error')));
    var p = JSON.parse(localStorage.getItem('ph_pkce') || '{}');
    localStorage.removeItem('ph_pkce');
    if (!p.v || p.s !== q.get('state')) throw new Error('로그인 확인에 실패했습니다. 다시 시도해 주세요.');
    await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: REDIRECT, code_verifier: p.v });
  }

  function savedAuth() { try { return JSON.parse(localStorage.getItem(LS)); } catch (e) { return null; } }
  function loggedIn() { return !!savedAuth(); }

  var _refreshing = null;
  async function token(interactive) {
    var a = savedAuth();
    if (a && a.at && Date.now() < a.exp) return a.at;
    if (a && a.rt) {
      if (!_refreshing) _refreshing = tokenRequest({ grant_type: 'refresh_token', refresh_token: a.rt })
        .finally(function () { _refreshing = null; });
      try { return (await _refreshing).at; } catch (e) { if (e.message === 'OFFLINE') throw e; localStorage.removeItem(LS); }
    }
    if (interactive) await login();
    throw new Error('LOGIN_REQUIRED');
  }

  async function graph(path, opts) {
    opts = opts || {};
    var t = await token(opts.interactive);
    var r = await fetch(GRAPH + path, {
      method: opts.method || 'GET',
      headers: Object.assign({ Authorization: 'Bearer ' + t }, opts.body ? { 'Content-Type': 'application/json' } : {}),
      body: opts.body ? JSON.stringify(opts.body) : undefined
    });
    if (r.status === 401) { localStorage.removeItem(LS); throw new Error('LOGIN_REQUIRED'); }
    return r;
  }

  /* ── 아이폰 안 저장소 (IndexedDB) ── */
  var _db;
  function idb() {
    if (_db) return _db;
    _db = new Promise(function (ok, no) {
      var r = indexedDB.open('ph', 1);
      r.onupgradeneeded = function () { r.result.createObjectStore('files'); };
      r.onsuccess = function () { ok(r.result); };
      r.onerror = function () { no(r.error); };
    });
    return _db;
  }
  async function idbGet(k) {
    var d = await idb();
    return new Promise(function (ok) { var r = d.transaction('files').objectStore('files').get(k); r.onsuccess = function () { ok(r.result); }; r.onerror = function () { ok(null); }; });
  }
  async function idbPut(k, v) {
    var d = await idb();
    return new Promise(function (ok) { var t = d.transaction('files', 'readwrite'); t.objectStore('files').put(v, k); t.oncomplete = ok; t.onerror = ok; });
  }

  function enc(path) { return path.split('/').map(encodeURIComponent).join('/'); }

  /* ── 데이터 파일 ── */
  // 바뀐 파일만 새로 받음 (eTag 비교)
  async function syncFile(name) {
    var cached = await idbGet(name);
    var itemPath = '/me/drive/root:/' + enc(CFG.DATA_PATH + '/' + name);
    var r = await graph(itemPath);
    if (r.status === 404) return { data: cached ? cached.data : {}, changed: false, missing: true };
    if (!r.ok) throw new Error(name + ' 정보를 읽지 못했습니다 (' + r.status + ')');
    var meta = await r.json();
    if (cached && cached.etag === meta.eTag) return { data: cached.data, changed: false };
    var data = await download(itemPath, meta);
    await idbPut(name, { etag: meta.eTag, data: data, at: Date.now() });
    return { data: data, changed: true };
  }

  // 파일 내용 받기: 원드라이브가 준 다운로드 주소 → 안 되면 Graph content 주소
  async function download(itemPath, meta) {
    var url = meta['@microsoft.graph.downloadUrl'] || meta['@content.downloadUrl'], f, why = '';
    if (url) {
      try { f = await fetch(url); if (!f.ok) { why = 'A' + f.status; f = null; } }
      catch (e) { why = 'A-' + e.message; f = null; }
    } else why = 'A-nourl';
    if (!f) {
      try { f = await graph(itemPath + ':/content'); if (!f.ok) { why += ' B' + f.status; f = null; } }
      catch (e) { if (e.message === 'LOGIN_REQUIRED') throw e; why += ' B-' + e.message; f = null; }
    }
    if (!f) throw new Error(itemPath.split('/').pop() + ' 다운로드 실패 (' + why + ')');
    var text = await f.text();
    return JSON.parse(text.replace(/^\uFEFF/, ''));
  }

  function pack(o) {
    return { db: o['database.json'] || {}, photos: o['photo_index.json'] || {}, weather: o['weather_cache.json'] || {}, holidays: o['holidays.json'] || {},
             people: o['people.json'] || {}, peopleExtra: o['people_extra.json'] || {}, movieExtra: o['movie_stats_extra.json'] || null, sex: o['sex_stats.json'] || null, words: o['words.json'] || null, geo: o['geo.json'] || null, theatersGeo: o['theaters_geo.json'] || null };
  }

  // 아이폰에 저장해 둔 데이터 (인터넷 없어도 바로 열림)
  async function loadCached() {
    var o = {}, any = false;
    for (var i = 0; i < FILES.length; i++) {
      var c = await idbGet(FILES[i]);
      if (c) { o[FILES[i]] = c.data; if (FILES[i] === 'database.json') any = true; }
    }
    return any ? pack(o) : null;
  }

  // 원드라이브에서 새 데이터 확인
  async function loadRemote(onProgress) {
    var o = {}, changed = false, missingDb = false;
    for (var i = 0; i < FILES.length; i++) {
      if (onProgress) onProgress(FILES[i]);
      var res = await syncFile(FILES[i]);
      o[FILES[i]] = res.data;
      if (res.changed) changed = true;
      if (res.missing && FILES[i] === 'database.json') missingDb = true;
    }
    if (missingDb) throw new Error('원드라이브에서 ' + CFG.DATA_PATH + '/database.json 을 찾지 못했습니다.');
    return { data: pack(o), changed: changed };
  }

  /* ── 사진 ── */
  // PC 경로 "E:\OneDrive\내 사진\..." → 원드라이브 경로 "내 사진/..."
  function drivePath(p) {
    var s = p.replace(/\\/g, '/');
    var m = s.match(/\/OneDrive[^\/]*\/(.*)$/i);
    return m ? m[1] : null;
  }
  var _thumbs = {};   // path → {m, l, how, why, t, keep}
  // 여러 요청을 한 번에. 원드라이브가 바쁘다고 하면(429·5xx) 그것만 잠시 뒤 다시
  async function batch(urls) {
    var out = [], left = urls.map(function (u, i) { return i; });
    for (var n = 0; n < 4 && left.length; n++) {
      if (n) await new Promise(function (ok) { setTimeout(ok, wait); });
      var wait = 800 * (n + 1), next = [];
      for (var i = 0; i < left.length; i += 20) {
        var part = left.slice(i, i + 20), r = await graph('/$batch', { method: 'POST', body: { requests: part.map(function (k) { return { id: String(k), method: 'GET', url: urls[k] }; }) } });
        if (!r.ok) { next = next.concat(part); continue; }
        ((await r.json()).responses || []).forEach(function (x) {
          out[+x.id] = x;
          if (x.status === 429 || x.status >= 500) { next.push(+x.id); var ra = +((x.headers || {})['Retry-After'] || 0) * 1000; wait = Math.max(wait, Math.min(ra, 8000)); }
        });
      }
      left = next;
    }
    return urls.map(function (u, i) { return out[i] || { status: 503 }; });
  }
  var TH = '/thumbnails?$select=medium,large';
  function urlOf(x) { var v = x.body && x.body.value && x.body.value[0]; return v && ((v.medium && v.medium.url) || (v.large && v.large.url)) ? { m: (v.medium || v.large).url, l: (v.large || v.medium).url } : null; }
  var _dateOf = null;   // 사진 → 목록의 날짜 (이름이 같은 사진 중 맞는 것을 고를 때)
  function dateOf(p) {
    var ph = window.Store && Store.photos; if (!ph) return '';
    if (!_dateOf || _dateOf.src !== ph) { _dateOf = { src: ph, map: {} }; Object.keys(ph).forEach(function (dk) { ph[dk].forEach(function (x) { _dateOf.map[x] = dk; }); }); }
    return _dateOf.map[p] || '';
  }
  async function thumbs(paths) {
    var need = paths.filter(function (p, i) { var c = _thumbs[p]; return paths.indexOf(p) === i && !(c && Date.now() - c.t < c.keep); });
    var put = function (p, u, how) { _thumbs[p] = { m: u.m, l: u.l, how: how, t: Date.now(), keep: 45 * 6e4 }; }, fail = function (p, why) { _thumbs[p] = { why: why, t: Date.now(), keep: why === 'busy' ? 0 : 5 * 6e4 }; };
    var todo = [], gone = [], noview = [];
    need.forEach(function (p) { if (drivePath(p)) todo.push(p); else fail(p, 'path'); });
    // 1) 목록에 적힌 자리
    var sortOut = function (p, x, how, lost) { var u = urlOf(x); if (u) put(p, u, how); else if (x.status === 404) lost.push(p); else if (x.status === 200) noview.push([p, x]); else fail(p, 'busy'); };
    (await batch(todo.map(function (p) { return '/me/drive/root:/' + enc(drivePath(p)) + ':' + TH; }))).forEach(function (x, i) { sortOut(todo[i], x, 'ok', gone); });
    // 2) 한글 이름의 저장 방식(맥·윈도우)이 다른 경우
    var alt = gone.map(function (p) { var d = drivePath(p), c = d.normalize('NFC'); return [p, c === d ? d.normalize('NFD') : c, d]; }), same = alt.filter(function (a) { return a[1] === a[2]; }).map(function (a) { return a[0]; });
    alt = alt.filter(function (a) { return a[1] !== a[2]; }); gone = same;
    (await batch(alt.map(function (a) { return '/me/drive/root:/' + enc(a[1]) + ':' + TH; }))).forEach(function (x, i) { sortOut(alt[i][0], x, 'ok', gone); });
    // 3) 다른 폴더로 옮긴 경우: 이름으로 찾되, 폴더 이름이나 찍은 날짜가 맞아야 인정
    var found = [], nm = function (s) { return String(s || '').normalize('NFC').toLowerCase(); };
    (await batch(gone.map(function (p) { return "/me/drive/root/search(q='" + encodeURIComponent(drivePath(p).split('/').pop().replace(/'/g, "''")) + "')?$top=50"; }))).forEach(function (x, i) {
      var p = gone[i], seg = drivePath(p).split('/'), name = nm(seg.pop()), dir = nm(seg.pop()), day = dateOf(p), best = null;
      if (x.status !== 200) return fail(p, x.status === 429 || x.status >= 500 ? 'busy' : 'gone');
      (x.body.value || []).forEach(function (f) {
        if (nm(f.name) !== name) return; var pr = f.parentReference || {}, d = nm(pr.name || decodeURIComponent(pr.path || '').split('/').pop());
        var n = (dir && d === dir ? 1 : 0) + (day && f.photo && String(f.photo.takenDateTime || '').slice(0, 10) === day ? 2 : 0); if (n && (!best || n > best.n)) best = { n: n, id: f.id };
      });
      if (best) found.push([p, best.id]); else fail(p, 'gone');
    });
    var lost2 = [];
    (await batch(found.map(function (a) { return '/me/drive/items/' + a[1] + TH; }))).forEach(function (x, i) { sortOut(found[i][0], x, 'moved', lost2); }); lost2.forEach(function (p) { fail(p, 'gone'); });
    // 4) 파일은 있는데 작은 미리보기가 없는 경우: 원본을 그대로
    var at = {}; found.forEach(function (a) { at[a[0]] = a[1]; });
    (await batch(noview.map(function (a) { var p = a[0]; return at[p] ? '/me/drive/items/' + at[p] : '/me/drive/root:/' + enc(drivePath(p)); }))).forEach(function (x, i) {
      var u = x.body && (x.body['@microsoft.graph.downloadUrl'] || x.body['@content.downloadUrl']); if (u) put(noview[i][0], { m: u, l: u }, 'orig'); else fail(noview[i][0], x.status === 429 || x.status >= 500 ? 'busy' : 'noview');
    });
    var out = {}; paths.forEach(function (p) { out[p] = _thumbs[p] || {}; }); return out;
  }

  window.PH_ONEDRIVE = {
    finishLogin: finishLogin, login: login, token: token, loggedIn: loggedIn,
    loadCached: loadCached, loadRemote: loadRemote, thumbs: thumbs,
    logout: function () { localStorage.removeItem(LS); indexedDB.deleteDatabase('ph'); location.reload(); }
  };
})();
