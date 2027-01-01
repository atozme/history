/* =========================================================
   쓰기 2/2: 하루 화면의 「쓰기」 버튼과 쓰기 화면, 원드라이브 저장
   - 이 파일에 문제가 생겨도 보기 기능은 그대로 돌아가도록 따로 둠
   ========================================================= */
(function () {
  'use strict';
  var OD = window.PH_ONEDRIVE, C = window.PH_CORE, W = (window.PH_CONFIG || {}).WRITE; if (!OD || !C || !W) return;
  var COPY = W.COPY !== false, TAIL = COPY ? '_사본' : '', G = 'https://graph.microsoft.com/v1.0', MEALS = ['breakfast', 'lunch', 'dinner'], MN = ['아침', '점심', '저녁'];
  var SY = [['ⓐ', '술', 'left'], ['Ⓜ', '영화', 'right'], ['Ⓓ', '드라마', 'right'], ['Ⓐ', '애니메이션', 'right'], ['Ⓒ', '콘서트', 'right'], ['Ⓣ', '연극&뮤지컬', 'right'], ['Ⓖ', '전시', 'right'], ['H', '섹스', 'left']];
  var $ = function (s) { return document.querySelector(s); }, E = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); };
  var two = function (n) { return ('0' + n).slice(-2); }, ymd = function (dk) { return dk.split('-').map(Number); }, move = function (dk, n) { var p = ymd(dk), d = new Date(p[0], p[1] - 1, p[2] + n); return d.getFullYear() + '-' + two(d.getMonth() + 1) + '-' + two(d.getDate()); }, wd = function (dk) { var p = ymd(dk); return (new Date(p[0], p[1] - 1, p[2]).getDay() + 6) % 7; };
  var same = function (a, b) { return JSON.stringify(a) === JSON.stringify(b); }, copy = function (o) { return JSON.parse(JSON.stringify(o)); }, today = function () { var d = new Date(); return d.getFullYear() + '-' + two(d.getMonth() + 1) + '-' + two(d.getDate()); };
  function get(k) { try { return JSON.parse(localStorage.getItem(k)) || {}; } catch (e) { return {}; } }
  function put(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
  var DR = 'ph_w_draft', LO = 'ph_w_local' + (COPY ? '_copy' : '');

  /* ── 원드라이브 ── */
  function enc(p) { return p.split('/').map(encodeURIComponent).join('/'); }
  async function graph(path, o) {
    o = o || {}; var t = await OD.token(), r, h = { Authorization: 'Bearer ' + t }; if (o.type) h['Content-Type'] = o.type;
    try { r = await fetch(G + path, { method: o.method || 'GET', headers: h, body: o.body, cache: 'no-store' }); } catch (e) { throw new Error('OFFLINE'); }
    if (r.status === 401) throw new Error('LOGIN_REQUIRED'); if (r.status === 403) throw new Error('NO_WRITE'); return r;
  }
  async function folder(p) {
    var out = [], url = '/me/drive/root:/' + enc(p) + ':/children?$select=id,name,eTag,size,file,lastModifiedDateTime,lastModifiedBy&$top=200';
    while (url) {
      var r = await graph(url); if (r.status === 404) throw new Error('원드라이브에서 「' + p + '」 폴더를 찾지 못했어요. config.js의 폴더 이름을 확인해 주세요.'); if (!r.ok) throw new Error('원드라이브 폴더를 읽지 못했어요 (' + r.status + ')');
      var j = await r.json(); out = out.concat(j.value || []); url = j['@odata.nextLink'] ? j['@odata.nextLink'].replace(G, '') : null;
    }
    return out.filter(function (f) { return f.file; }).map(function (f) { return { id: f.id, name: f.name, key: f.name.normalize('NFC'), eTag: f.eTag, at: f.lastModifiedDateTime || '', by: f.lastModifiedBy || {} }; });
  }
  async function tag(f) { var r = await graph('/me/drive/items/' + f.id); if (!r.ok) throw new Error(f.key + ' 정보를 읽지 못했어요 (' + r.status + ')'); return r.json(); }
  async function down(f) {
    var m = await tag(f), url = m['@microsoft.graph.downloadUrl'] || m['@content.downloadUrl'], r = null;
    if (url) { try { r = await fetch(url, { cache: 'no-store' }); if (!r.ok) r = null; } catch (e) { r = null; } }
    if (!r) { r = await graph('/me/drive/items/' + f.id + '/content'); if (!r.ok) throw new Error(f.key + '을(를) 받지 못했어요 (' + r.status + ')'); }
    return { buf: await r.arrayBuffer(), eTag: m.eTag };
  }
  async function up(path, data, name, fresh) {
    var r = await graph(path + (fresh ? '?@microsoft.graph.conflictBehavior=fail' : ''), { method: 'PUT', body: data, type: 'application/octet-stream' });
    if (r.status === 423 || r.status === 409) throw Object.assign(new Error(fresh ? 'EXISTS' : 'LOCKED'), { file: name }); if (!r.ok) throw new Error(name + '을(를) 저장하지 못했어요 (' + r.status + ')'); return r.json();
  }
  /* 두 파일의 규칙: 이름 찾기, 읽기, 고치기, 새해 파일 만들기 */
  var KIND = {
    d: { dir: W.DIARY, ext: '.xlsx', name: function (y) { return y + '년'; }, tpl: /기본\s*틀.*\.xlsx$/, open: C.openDiary, read: C.readDiary, write: C.writeDiary, make: C.newDiary, ko: '다이어리' },
    m: { dir: W.MEAL, ext: '.hwpx', name: function (y) { return '식단_' + y + '년'; }, tpl: /식단.*틀.*\.hwpx$/, open: C.openMeal, read: C.readMeal, write: C.writeMeal, make: C.newMeal, ko: '식단표' }
  };
  var mem = {};   // 이미 받은 파일 (이름 → eTag와 내용)
  async function load(k, y) {
    var K = KIND[k], fs = await folder(K.dir), flat = function (s) { return s.toLowerCase().replace(/[\s_]/g, ''); };
    var pick = function (n) { return fs.filter(function (f) { return flat(f.key) === flat(n); })[0]; }, want = K.name(y) + TAIL + K.ext, f = pick(want), o = { k: k, y: y, want: f ? f.key : want, f: f || null }, src = f || pick(K.name(y) + K.ext);
    if (src) {
      var c = mem[src.id]; if (!c || c.eTag !== src.eTag) { var g = await down(src); c = mem[src.id] = { eTag: g.eTag, buf: g.buf, doc: await K.open(g.buf) }; }
      o.buf = c.buf; o.doc = c.doc; o.eTag = c.eTag;
    } else {   // 새해: 틀을 읽기만 해서 새 파일로
      var t = fs.filter(function (x) { return K.tpl.test(x.key); })[0]; if (!t) throw new Error(y + '년 ' + K.ko + '도, 빈 틀도 「' + K.dir + '」 폴더에 없어요. 틀 파일(' + (k === 'd' ? '다이어리_기본틀.xlsx' : '식단표_틀.hwpx') + ')을 그 폴더에 넣어 주세요.');
      o.buf = await K.make((await down(t)).buf, y); o.doc = await K.open(o.buf); o.made = true;
    }
    return o;
  }
  function view(D, M, dk) { var p = ymd(dk), a = C.readDiary(D.doc, p[0], p[1], p[2]), m = C.readMeal(M.doc, p[0], p[1], p[2]); return { text: a.text, left: a.left, right: a.right, run: a.run, red: a.red, m0: m[0], m1: m[1], m2: m[2] }; }
  var FN = { text: '일기', left: '기호', right: '기호', run: '운동', red: '빨간 날', m0: '아침', m1: '점심', m2: '저녁' }, DF = ['text', 'left', 'right', 'run', 'red'], MF = ['m0', 'm1', 'm2'];
  /* 파일 하나 저장: 첫 저장이면 그날의 원본을 백업하고, 바꾼 칸만 고친 뒤, 만든 파일을 다시 읽어 확인하고 올림 */
  async function store(o, dk, ch) { return storeAll(o, [[dk, ch]]); }
  async function storeAll(o, days) {
    var K = KIND[o.k], buf = o.buf, out, i, todo = days.map(function (d) { var a = {}; Object.keys(d[1]).forEach(function (f) { a[o.k === 'm' ? f.slice(1) : f] = d[1][f]; }); return { p: ymd(d[0]), a: a }; });
    for (i = 0; i < todo.length; i++) { out = await K.write(buf, todo[i].p[0], todo[i].p[1], todo[i].p[2], todo[i].a); buf = out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength); }
    var doc = await K.open(buf); if (!todo.every(function (d) { var got = K.read(doc, d.p[0], d.p[1], d.p[2]); return Object.keys(d.a).every(function (f) { return same(got[f], d.a[f]); }); })) throw new Error(K.ko + '에 넣은 내용이 다르게 나와서 저장하지 않았어요.');
    if (o.f) {
      if ((await tag(o.f)).eTag !== o.eTag) throw new Error('CHANGED');
      var bk = 'ph_w_bk_' + o.want; if (get(bk).d !== today()) { try { await up('/me/drive/root:/' + enc(W.BACKUP + '/' + today() + '_' + o.want) + ':/content', o.buf, '백업', true); } catch (e) { if (e.message !== 'EXISTS') throw e; } put(bk, { d: today() }); }
      await up('/me/drive/items/' + o.f.id + '/content', out, o.want);
    } else await up('/me/drive/root:/' + enc(K.dir + '/' + o.want) + ':/content', out, o.want, true);
  }

  /* ── 저장하자마자 하루 화면에 보이기 (NAS가 갱신하면 그쪽 것으로 바뀜) ── */
  function html(lines) { return lines.map(function (l) { return l.map(function (q) { var t = E(q[1]); return q[0] === 'place' ? '<span style="font-weight:bold">' + t + '</span>' : q[0] === 'drink' ? '<span style="background:#ff0000; padding:0 3px; border-radius:2px;color:#fff">' + t + '</span>' : t; }).join(''); }).join('<br>'); }
  function bare(s) { return String(s || '').replace(/<[^>]*>|\s/g, ''); }
  function day(r) { return bare(r.diary) + '|' + MEALS.map(function (k) { return bare((r.meals || {})[k]); }).join('|'); }
  function overlay(db) {
    if (!db) return db; var L = get(LO), dirty = false;
    Object.keys(L).forEach(function (dk) {
      var x = L[dk], r = db[dk] || {};
      var done = !COPY && (day(r) === day(x) || (Array.isArray(x.was) && x.was.indexOf(day(r)) < 0));   // 같아졌거나, 저장한 뒤로 나스가 새로 읽었으면
      if (done || Date.now() - x.at > 3 * 864e5) { delete L[dk]; dirty = true; return; }
      db[dk] = Object.assign({}, r, { diary: x.diary || undefined, meals: x.meals });
    });
    if (dirty) put(LO, L); return db;
  }
  var lr = OD.loadRemote, lc = OD.loadCached;
  OD.loadRemote = async function (f) { var r = await lr(f); overlay(r.data.db); return r; }; OD.loadCached = async function () { var r = await lc(); if (r) overlay(r.db); return r; };
  function show(dk, v) {
    var L = get(LO), s = [v.left, v.right].filter(Boolean).join(' '), r = Store.db[dk] || {}, old = L[dk], x = { diary: s + (s && (v.text || COPY) ? '\n' : '') + (COPY ? '〔사본에 저장한 내용〕\n' : '') + v.text, meals: { breakfast: html(v.m0), lunch: html(v.m1), dinner: html(v.m2) }, at: Date.now() };
    x.was = old && Array.isArray(old.was) ? old.was.concat(day(old)) : [day(r)]; L[dk] = x; put(LO, L); Store.db[dk] = Object.assign({}, r, { diary: x.diary || undefined, meals: x.meals });
  }

  /* ── 식단 글칸: 글은 textarea가, 볼드와 음영은 글자마다 붙인 종류로 뒤에서 그림 ── */
  function Rich(el, lines, onchange) {
    var ta = el.querySelector('textarea'), bg = el.querySelector('.wr-bg'), self = this, kinds = [], text = '';
    var set = function (ls) { text = ls.map(function (l) { return l.map(function (q) { return q[1]; }).join(''); }).join('\n'); kinds = []; ls.forEach(function (l, i) { if (i) kinds.push('text'); l.forEach(function (q) { for (var j = 0; j < q[1].length; j++) kinds.push(q[0]); }); }); ta.value = text; draw(); };
    var draw = function () { var h = '', i = 0; while (i < text.length) { var k = kinds[i], j = i; while (j < text.length && kinds[j] === k) j++; var t = E(text.slice(i, j)); h += k === 'text' ? t : '<span class="wr-' + k + '">' + t + '</span>'; i = j; } bg.innerHTML = h + '\u200b'; ta.style.height = 'auto'; ta.style.height = Math.max(ta.scrollHeight, 46) + 'px'; };
    this.sync = function () {   // 바뀐 자리만 찾아 나머지 글자의 종류를 지킴
      var v = ta.value; if (v === text) return; var end = ta.selectionStart, a = 0, b = 0, m = Math.min(v.length, text.length), lim = Math.max(0, v.length - (end || 0));
      while (b < m && b < lim && v[v.length - 1 - b] === text[text.length - 1 - b]) b++; while (a < m - b && v[a] === text[a]) a++;
      var del = kinds.slice(a, text.length - b), n = v.length - a - b, L = kinds[a - 1], R = kinds[text.length - b], ins = del.length ? del[0] : L && L === R && text[a - 1] !== '\n' ? L : 'text', add = [];
      for (var i = 0; i < n; i++) add.push(v[a + i] === '\n' ? 'text' : ins); kinds = kinds.slice(0, a).concat(add, kinds.slice(text.length - b)); text = v; draw(); onchange();
    };
    /* 지금 쓰던 말: 쉼표나 줄 처음부터 커서까지 */
    var word = function () {
      var e = ta.selectionStart, s; while (e > 0 && /[ ,]/.test(text[e - 1])) e--;
      s = e; while (s > 0 && text[s - 1] !== ',' && text[s - 1] !== '\n') s--; while (s < e && text[s] === ' ') s++; return [s, e];
    };
    this.mark = function (k) {
      var s = ta.selectionStart, e = ta.selectionEnd, r = [s, e], i; self.sync();
      if (s === e) { r = word(); if (r[0] === r[1]) return false; var c = kinds[r[1] - 1]; if (c === k) { while (r[0] < r[1] && kinds[r[0]] !== k) r[0]++; } else for (i = r[1] - 1; i >= r[0]; i--) if (kinds[i] !== c && text[i] !== ' ') { r[0] = i + 1; break; } while (r[0] < r[1] && text[r[0]] === ' ') r[0]++; }
      var all = true; for (i = r[0]; i < r[1]; i++) if (kinds[i] !== k && !/\s/.test(text[i])) all = false;
      for (i = r[0]; i < r[1]; i++) kinds[i] = all || text[i] === '\n' ? 'text' : k; draw(); onchange(); return true;
    };
    this.word = function () { var r = word(); return ta.selectionStart === r[1] ? { t: text.slice(r[0], r[1]), r: r } : null; };
    this.fill = function (t, k) { var r = word(), tail = k === 'place' ? ' ' : ''; if (text[r[1]] === ' ') tail = ''; ta.value = text.slice(0, r[0]) + t + tail + text.slice(r[1]); ta.setSelectionRange(r[0] + t.length + tail.length, r[0] + t.length + tail.length); var kk = kinds.slice(0, r[0]); for (var i = 0; i < t.length; i++) kk.push(k); if (tail) kk.push('text'); kinds = kk.concat(kinds.slice(r[1])); text = ta.value; draw(); onchange(); };
    this.lines = function () { var out = [[]]; for (var i = 0; i < text.length; i++) { if (text[i] === '\n') { out.push([]); continue; } var l = out[out.length - 1]; if (l.length && l[l.length - 1][0] === kinds[i]) l[l.length - 1][1] += text[i]; else l.push([kinds[i], text[i]]); } return C.norm(out); };
    this.draw = draw; this.set = set; ta.addEventListener('input', self.sync); set(lines);
  }

  /* ── 화면 ── */
  var css = document.createElement('style');
  css.textContent = '.wr-fab{position:fixed;right:16px;bottom:calc(max(8px,calc(var(--safe-bot) - 12px)) + 76px);z-index:12;background:#2f6bd0;color:#fff;font-size:15.5px;font-weight:700;padding:12px 18px;border-radius:26px;box-shadow:0 4px 16px rgba(0,0,0,.5)}' +
    '.wr{position:fixed;inset:0;z-index:45;background:var(--bg);display:none;flex-direction:column}.wr.on{display:flex}.wr-top{flex-shrink:0;background:#0a0a0a;border-bottom:1px solid var(--line);padding:calc(var(--safe-top) + 10px) 14px 8px}.wr-r{display:flex;align-items:center;justify-content:space-between}' +
    '.wr-r>button{min-height:40px;min-width:64px;font-size:16px;color:#aaa}.wr-save{background:#2f6bd0!important;color:#fff!important;font-weight:700;border-radius:20px}.wr-save:disabled{opacity:.45}.wr-day{position:relative;font-size:18px;font-weight:700;color:#eee;padding:6px 10px}.wr-day small{font-size:12px;color:#888;margin-left:5px}.wr-day input{position:absolute;inset:0;width:100%;height:100%;opacity:0}' +
    '.wr-week{display:flex;align-items:center;margin-top:4px}.wr-week button{flex:1;text-align:center;border-radius:10px;padding:4px 0 5px;font-size:15px;color:#bbb;min-height:46px;line-height:1.35}.wr-week button span{display:block;font-size:10.5px;color:#777}.wr-week button i{display:block;width:5px;height:5px;border-radius:3px;margin:1px auto 0;background:transparent}.wr-week button.has i{background:var(--blue)}.wr-week button.dr i{background:#e8a23a}.wr-week button.on{background:#262626;color:#fff;font-weight:700}.wr-week button.nv{flex:0 0 30px;font-size:22px;color:#777}.wr-week .sun{color:var(--sun)}.wr-week .sat{color:var(--sat)}' +
    '.wr-body{flex:1;overflow-y:auto;-webkit-overflow-scrolling:touch;padding:12px 14px calc(var(--safe-bot) + 90px)}.wr-note{font-size:13px;color:#e0b060;background:#2a2212;border-radius:10px;padding:8px 12px;margin-bottom:12px;line-height:1.55}.wr-h{display:flex;align-items:center;justify-content:space-between;font-size:13px;color:#8a8a8a;font-weight:700;margin:18px 0 7px}' +
    '.wr-sy{display:grid;grid-template-columns:repeat(3,1fr);gap:7px}.wr-sy div{display:flex;background:#1b1b1b;border:1px solid #2b2b2b;border-radius:12px;overflow:hidden}.wr-sy button{min-height:48px;font-size:13.5px;color:#aaa}.wr-sy .p{flex:1;padding:0 6px;line-height:1.25;min-width:0}.wr-sy .p b{display:block;font-size:15px;color:#666;font-weight:600}.wr-sy .on{border-color:#3d5f96;background:#16233a}.wr-sy .on.r{border-color:#8a3b37;background:#321817}.wr-sy .on.g{border-color:#4f7a3a;background:#1c2f14}.wr-sy .on .p{color:#ddd}.wr-sy .on .p b{color:#7fb0ff}.wr-sy .on.r .p b{color:#ff8a82}.wr-sy .on.g .p b{color:#a6d98a}.wr-sy .mi{width:34px;font-size:20px;color:#999;border-left:1px solid rgba(255,255,255,.09)}' +
    '.wr textarea,.wr-bg{width:100%;font:16.5px/1.7 -apple-system,"Apple SD Gothic Neo","Noto Sans KR",sans-serif;letter-spacing:0;padding:10px 12px;border:1px solid #2b2b2b;border-radius:12px;white-space:pre-wrap;word-break:keep-all;overflow-wrap:break-word;margin:0;display:block;resize:none;overflow:hidden}.wr textarea{background:#171717;color:#ddd;-webkit-appearance:none;appearance:none}.wr textarea:focus{outline:none;border-color:#3d6fc4}.wr textarea::placeholder{color:#555}' +
    '.wr-rich{position:relative;background:#171717;border-radius:12px}.wr-rich textarea{position:relative;background:transparent;color:transparent;caret-color:#7fb0ff;-webkit-text-fill-color:transparent}.wr-rich textarea::placeholder{-webkit-text-fill-color:#555}.wr-bg{position:absolute;inset:0;color:#ddd;border-color:transparent!important;pointer-events:none}.wr-place{color:#fff;-webkit-text-stroke:.7px #fff}.wr-drink{background:#c81e1e;color:#fff;border-radius:3px}' +
    '.wr-bt{display:flex;gap:6px}.wr-bt button{min-height:36px;padding:0 14px;border-radius:10px;background:#242424;color:#ddd;font-size:14px}.wr-bt .b{font-weight:800}.wr-bt .d{background:#7d1a1a;color:#fff}.wr-sg{display:flex;gap:6px;overflow-x:auto;margin-top:6px}.wr-sg:empty{display:none}.wr-sg button{flex-shrink:0;min-height:36px;padding:0 12px;border-radius:18px;background:#202c40;color:#cfe0ff;font-size:14px}.wr-sg button.k-drink{background:#3a1c1c;color:#ffd0cc}' +
    '.wr-in{margin-top:8px;padding-top:8px;border-top:1px solid #4a3c1c;color:#cbb27a}.wr-in small{color:#a08a55}.wr-ask>div{max-height:88vh;max-height:88dvh;overflow-y:auto}.wr-ml{max-height:48vh;overflow-y:auto;margin:10px 0 4px;border-top:1px solid #333}.wr-md{font-size:14px;font-weight:700;color:#8fb6ff;margin:12px 0 2px}.wr-mi{display:flex;gap:10px;align-items:flex-start;padding:7px 0;font-size:14.5px;line-height:1.5}.wr-mi input{width:22px;height:22px;flex:none;margin-top:1px;accent-color:#2f6bd0}.wr-mi b{color:#aaa;font-weight:600;margin-right:4px}.wr-mi small{display:block;color:#e0b060;font-size:12.5px}.wr-lk{font-size:13px;color:#888;min-height:36px;padding:0 4px}.wr-lk.on{color:var(--red)}.wr-ask{position:fixed;inset:0;z-index:48;background:rgba(0,0,0,.6);display:flex;align-items:flex-end;justify-content:center}.wr-ask>div{background:#1c1c1c;width:100%;max-width:520px;border-radius:18px 18px 0 0;padding:20px 18px calc(var(--safe-bot) + 18px);font-size:15.5px;line-height:1.6;color:#ddd}.wr-ask button{display:block;width:100%;min-height:48px;border-radius:12px;background:#2a2a2a;color:#ddd;font-size:16px;margin-top:9px}.wr-ask button.m{background:#2f6bd0;color:#fff;font-weight:700}.wr-wait{color:#777;text-align:center;padding:60px 10px;line-height:1.8}' +
    '@media (min-width:700px){.wr-top,.wr-body{padding-left:max(18px,calc((100vw - 760px)/2));padding-right:max(18px,calc((100vw - 760px)/2))}.wr-sy{grid-template-columns:repeat(5,1fr)}.wr textarea,.wr-bg{font-size:17.5px}.wr-ask{align-items:center}.wr-ask>div{border-radius:18px}}' +
    '@media (min-width:1000px) and (min-height:600px){.wr-top,.wr-body{padding-left:28px;padding-right:28px}.wr-two{display:grid;grid-template-columns:minmax(0,1.1fr) minmax(0,1fr);gap:28px;align-items:start}.wr-sy{grid-template-columns:repeat(9,1fr)}.wr-sy button{font-size:12.5px}.wr-sy .mi{width:28px}.wr-fab{right:max(24px,calc((100vw - var(--sidew) - 760px)/2))}}';
  document.head.appendChild(css);
  var fab = document.createElement('button'), P = document.createElement('section'), cur = null, rich = [], seq = 0, busy = false;
  fab.className = 'wr-fab'; fab.textContent = '✏️ 쓰기'; P.className = 'wr'; P.setAttribute('aria-label', '쓰기');
  document.addEventListener('DOMContentLoaded', function () { document.body.appendChild(fab); document.body.appendChild(P); });
  fab.onclick = function () { var dk = selDate, h = new Date().getHours(); if (dk === today() && h < 5) { dk = move(dk, -1); toast('새벽이라 어제 날짜로 열었어요'); } open(dk); };
  var say = function (e) {
    var m = e && e.message || String(e);
    return m === 'OFFLINE' ? '인터넷에 연결되어 있지 않아요.' : m === 'LOGIN_REQUIRED' ? '원드라이브에 다시 로그인해야 해요.' : m === 'NO_WRITE' ? '원드라이브에 쓸 권한이 없어요. 다시 로그인해 주세요.' : m === 'LOCKED' ? e.file + '이(가) 다른 곳에서 열려 있어요. 엑셀이나 한글을 닫고 다시 저장해 주세요.' : m === 'CHANGED' || m === 'EXISTS' ? '저장하는 사이에 파일이 바뀌었어요. 다시 저장을 눌러 주세요.' : m;
  };
  function ask(msg, bs) { return new Promise(function (ok) { var d = document.createElement('div'); d.className = 'wr-ask'; d.innerHTML = '<div role="dialog">' + msg + bs.map(function (b, i) { return '<button data-i="' + i + '"' + (i ? '' : ' class="m"') + '>' + b + '</button>'; }).join('') + '</div>'; d.onclick = function (e) { var b = e.target.closest('button'); if (b) { d.remove(); ok(+b.dataset.i); } }; P.appendChild(d); }); }
  function keep() { var a = get(DR); if (same(cur.ed, cur.base)) delete a[cur.dk]; else a[cur.dk] = { ed: cur.ed, base: cur.base, copy: COPY }; put(DR, a); week(); var b = P.querySelector('.wr-save'); if (b) b.disabled = busy || same(cur.ed, cur.base); }
  function draft(dk) { var x = get(DR)[dk]; return x && (x.copy === COPY || !COPY) ? x : null; }
  function week() {
    var w = P.querySelector('.wr-week'); if (!w) return; var m = move(cur.dk, -wd(cur.dk)), a = get(DR), h = '<button class="nv" data-w="-7" aria-label="지난주">‹</button>';
    for (var i = 0; i < 7; i++) { var k = move(m, i), r = Store.db[k] || {}; h += '<button data-k="' + k + '" class="' + (k === cur.dk ? 'on ' : '') + (draft(k) ? 'dr ' : r.diary ? 'has ' : '') + (i === 6 || Store.holidays[k] ? 'sun' : i === 5 ? 'sat' : '') + '"><span>' + '월화수목금토일'.charAt(i) + '</span>' + +k.slice(8) + '<i></i></button>'; }
    w.innerHTML = h + '<button class="nv" data-w="7" aria-label="다음 주">›</button>';
  }
  function syms() {
    var h = SY.map(function (s, i) { var l = C.symParse(cur.ed[s[2]]).filter(function (x) { return x.s === s[0]; })[0], n = l ? l.n : 0; return '<div class="' + (n ? 'on' : '') + (s[2] === 'left' ? ' r' : '') + '"><button class="p" data-s="' + i + '" aria-pressed="' + !!n + '"><b>' + (n ? C.symText([{ s: s[0], n: n }]) : s[0]) + '</b>' + E(s[1]) + '</button>' + (n ? '<button class="mi" data-m="' + i + '" aria-label="' + E(s[1]) + ' 하나 빼기">−</button>' : '') + '</div>'; }).join('');
    P.querySelector('.wr-sy').innerHTML = h + '<div class="' + (cur.ed.run ? 'on g' : '') + '"><button class="p" data-run="1" aria-pressed="' + cur.ed.run + '"><b>' + (cur.ed.run ? '했음' : '–') + '</b>운동</button></div>';
  }
  function head() {
    var p = ymd(cur.dk);
    return '<div class="wr-top"><div class="wr-r"><button data-x="close">닫기</button><label class="wr-day">' + p[1] + '월 ' + p[2] + '일 ' + '월화수목금토일'.charAt(wd(cur.dk)) + '<small>' + p[0] + ' ▾</small><input type="date" value="' + cur.dk + '" aria-label="날짜 고르기"></label><button class="wr-save" data-x="save" disabled>저장</button></div><div class="wr-week"></div></div>';
  }
  function draw(note) {
    var e = cur.ed, sc = P.querySelector('.wr-body');
    P.innerHTML = head() + '<div class="wr-body">' + (note ? '<div class="wr-note">' + note + '</div>' : '') + (COPY ? '<div class="wr-note">시험 중이에요. 원본 말고 이름 끝에 「사본」이 붙은 파일에 저장해요.</div>' : '') +
      '<div class="wr-h"><span>기호</span><button class="wr-lk' + (e.red ? ' on' : '') + '" data-x="red"' + (wd(cur.dk) === 6 ? ' hidden' : '') + '>' + (e.red ? '빨간 날 ✓' : '빨간 날로 바꾸기') + '</button></div><div class="wr-sy"></div><div class="wr-two"><div><div class="wr-h"><span>일기</span></div><textarea id="wrText" placeholder="오늘 있었던 일" autocomplete="off" rows="6"></textarea></div><div>' +
      MN.map(function (n, i) { return '<div class="wr-h"><span>' + n + '</span><div class="wr-bt" data-c="' + i + '"><button class="b" data-b="place">볼드</button><button class="d" data-b="drink">술</button></div></div><div class="wr-rich"><div class="wr-bg" aria-hidden="true"></div><textarea aria-label="' + n + '" autocomplete="off" rows="1"></textarea></div><div class="wr-sg" data-g="' + i + '"></div>'; }).join('') + '</div></div>' + (COPY ? '' : '<button class="wr-lk" data-x="look" style="display:block;margin:26px auto 0;text-decoration:underline">원본에 다 들어갔는지 점검하기</button>') + '</div>';
    var t = $('#wrText'), grow = function () { t.style.height = 'auto'; t.style.height = Math.max(t.scrollHeight, 150) + 'px'; }; t.value = e.text; grow(); t.addEventListener('input', function () { cur.ed.text = t.value; grow(); keep(); });
    rich = [].map.call(P.querySelectorAll('.wr-rich'), function (el, i) { var ta = el.querySelector('textarea'), r = new Rich(el, e['m' + i], function () { if (rich[i]) { cur.ed['m' + i] = r.lines(); keep(); hint(i); } }); ta.addEventListener('blur', function () { setTimeout(function () { var g = P.querySelector('[data-g="' + i + '"]'); if (g && document.activeElement !== ta) g.innerHTML = ''; }, 250); }); return r; });
    syms(); keep();
  }
  /* 전에 간 식당·마신 술 (이 기기에 있는 기록에서만 찾음) */
  var words = null;
  function past() {
    if (words) return words; var m = {}, ks = Object.keys(Store.db).sort();
    ks.slice(-1500).forEach(function (k) { var x = Store.db[k].meals || {}; MEALS.forEach(function (n) { String(x[n] || '').replace(/<span style="([^"]*)">([^<]*)<\/span>/g, function (_, s, t) { var d = /background/.test(s); t = t.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>'); (d ? t.split(',') : [t]).forEach(function (q) { q = q.replace(d ? /\s*[\d.]+\s*(ml|잔|병|캔|L)?\s*$/i : /$^/, '').trim(); if (q.length < 2 || q.length > 24) return; var i = (d ? 'drink|' : 'place|') + q; m[i] = (m[i] || 0) + 1; }); }); }); });
    return (words = Object.keys(m).map(function (i) { return { k: i.slice(0, 5), t: i.slice(6), n: m[i] }; }).sort(function (a, b) { return b.n - a.n; }));
  }
  function hint(i) {
    var g = P.querySelector('[data-g="' + i + '"]'), w = rich[i].word(), t = w && w.t.replace(/\s/g, ''); if (!t) { g.innerHTML = ''; return; }
    g.innerHTML = past().filter(function (x) { var q = x.t.replace(/\s/g, ''); return q !== t && q.indexOf(t) === 0; }).slice(0, 5).map(function (x) { return '<button class="k-' + x.k + '" data-t="' + E(x.t) + '" data-k2="' + x.k + '">' + E(x.t) + '</button>'; }).join('');
  }
  var EMPTY = { text: '', left: '', right: '', run: false, red: false, m0: [], m1: [], m2: [] };
  async function open(dk) {
    var my = ++seq, d = draft(dk); words = null; cur = { dk: dk, base: copy(EMPTY), ed: copy(EMPTY) }; P.classList.add('on'); P.innerHTML = head() + '<div class="wr-body"><div class="wr-wait">원드라이브에서 읽는 중…</div></div>'; week();
    try {
      var y = ymd(dk)[0], a = await Promise.all([load('d', y), load('m', y)]); if (my !== seq) return; var v = view(a[0], a[1], dk);
      cur.base = d ? d.base : v; cur.ed = d ? d.ed : copy(v);
      if (d) DF.concat(MF).forEach(function (f) { if (same(d.ed[f], d.base[f])) { cur.base[f] = v[f]; cur.ed[f] = copy(v[f]); } });   // 손대지 않은 칸은 최신으로
      cur.ready = true; draw(d ? '저장하지 않고 닫았던 내용을 다시 열었어요. <button class="wr-lk" data-x="drop" style="text-decoration:underline">버리고 새로 열기</button>' : a[0].made || a[1].made ? y + '년 파일이 아직 없어서, 저장할 때 틀로 새로 만들어요.' : ''); look2();
    } catch (e) {
      if (my !== seq) return;
      if (e.message === 'OFFLINE') { if (d) { cur.base = d.base; cur.ed = d.ed; } cur.off = true; cur.ready = true; draw('인터넷이 없어서 이미 적힌 내용을 못 읽었어요. 여기 쓴 것은 이 기기에 보관되니, 연결되면 저장해 주세요.'); return; }
      P.querySelector('.wr-body').innerHTML = '<div class="wr-wait">' + E(say(e)) + '<br><br>' + (/LOGIN|NO_WRITE/.test(e.message) ? '<button class="login-btn" style="display:inline-block" data-x="login">다시 로그인</button>' : '<button class="morebtn" data-x="again">다시 시도</button>') + '</div>'; console.warn(e);
    }
  }
  /* ── 시험 때 「_사본」 파일에만 적은 내용을 골라서 원본으로 ── */
  var NO = 'ph_w_noask', LG2 = 'ph_w_log', left0 = null;
  function txt(f, v) { return f === 'run' || f === 'red' ? (v ? '표시' : '') : typeof v === 'string' ? v : v.map(function (l) { return l.map(function (q) { return q[1]; }).join(''); }).join(' / '); }
  /* 이 기기에서 원본에 저장한 것을 열흘 동안 기억. PC가 옛 파일로 덮어써서 되돌아가면 알려 주려고 */
  function logged(dk, was, now) { if (COPY) return; var L = get(LG2); Object.keys(L).forEach(function (k) { if (Date.now() - L[k].at > 864e6) delete L[k]; }); DF.concat(MF).forEach(function (f) { if (f in now && !same(was[f], now[f])) { var k = dk + '|' + f, o = L[k]; L[k] = { b: o ? o.b.concat([o.v]) .slice(-6) : [was[f]], v: now[f], at: Date.now() }; if (o && !same(o.v, was[f])) L[k].b.push(was[f]); } }); put(LG2, L); }
  async function leftovers() {
    var out = [], info = [], bad = [], ks = ['d', 'm'], seen = {};
    for (var i = 0; i < 2; i++) {
      var K = KIND[ks[i]], all = await folder(K.dir), fs = all.filter(function (f) { return /사본/.test(f.key) && f.key.slice(-K.ext.length) === K.ext && /(\d{4})년/.test(f.key); }), y0 = +today().slice(0, 4), L = get(LG2), ys = {};
      Object.keys(L).forEach(function (k) { var f = k.split('|')[1]; if ((MF.indexOf(f) >= 0) === !!i) ys[k.slice(0, 4)] = 1; });
      all.forEach(function (f) { if (f.key.slice(-K.ext.length) === K.ext && f.key.indexOf(y0 + '년') >= 0) info.push(f); });
      for (var j = 0; j < fs.length; j++) {
        try {
          var y = +fs[j].key.match(/(\d{4})년/)[1], A = await K.open((await down(fs[j])).buf), B = await load(ks[i], y);
          for (var dk = y + '-01-01'; +dk.slice(0, 4) === y; dk = move(dk, 1)) {
            var p = ymd(dk), a, b; try { a = K.read(A, p[0], p[1], p[2]); b = K.read(B.doc, p[0], p[1], p[2]); } catch (e) { continue; }
            (i ? [0, 1, 2] : DF).forEach(function (f) { var t = i ? 'm' + f : f, u = txt(t, a[f]), v = txt(t, b[f]); if (!u.trim() || same(a[f], b[f]) || seen[dk + '|' + t]) return; seen[dk + '|' + t] = 1; out.push({ k: ks[i], y: y, dk: dk, f: t, v: a[f], was: b[f], u: u, w: v, on: !v.trim() || bare(u).indexOf(bare(v)) >= 0 }); });
          }
        } catch (e) { if (/OFFLINE|LOGIN/.test(e.message)) throw e; console.warn(e); bad.push(fs[j].key + (/central directory|zip/i.test(e.message) ? '' : ' (' + say(e) + ')')); }
      }
      for (var y2 in ys) {
        var C2 = await load(ks[i], +y2); Object.keys(L).forEach(function (k) {
          var dk = k.split('|')[0], t = k.split('|')[1]; if (dk.slice(0, 4) !== y2 || (MF.indexOf(t) >= 0) !== !!i) return; var p = ymd(dk), n; try { n = K.read(C2.doc, p[0], p[1], p[2])[i ? t.slice(1) : t]; } catch (e) { return; }
          if (same(n, L[k].v) || !L[k].b.some(function (x) { return same(x, n); }) || !txt(t, L[k].v).trim()) return; out = out.filter(function (x) { return x.dk !== dk || x.f !== t; }); out.push({ k: ks[i], y: +y2, dk: dk, f: t, v: L[k].v, was: n, u: txt(t, L[k].v), w: txt(t, n), on: true, back: true });
        });
      }
    }
    out.sort(function (a, b) { return a.dk < b.dk ? -1 : a.dk > b.dk ? 1 : 0; }); out.info = info; out.bad = bad; return out;
  }
  function bar(h) { var B = P.querySelector('.wr-body'), d = P.querySelector('.wr-mv'); if (!B) return null; if (!d) { d = document.createElement('div'); d.className = 'wr-note wr-mv'; B.insertBefore(d, B.firstChild); } d.innerHTML = h; return d; }
  function when(t) { var d = new Date(t); return isNaN(d) ? '' : (d.getMonth() + 1) + '월 ' + d.getDate() + '일 ' + two(d.getHours()) + ':' + two(d.getMinutes()); }
  /* hand: 「원본 점검」을 직접 눌렀을 때. 찾은 것이 없어도, 못 읽었어도 결과를 꼭 보여 줌 */
  async function look2(hand) {
    if (COPY) return; if (hand) { left0 = null; bar('원본과 사본을 비교하는 중…'); }
    try {
      if (!left0) left0 = leftovers(); var l = await left0; if (!P.querySelector('.wr-body')) return; var n = {}; l.forEach(function (x) { n[x.dk] = 1; }); n = Object.keys(n).length; if (!hand && get(NO).n === sig(l)) return;
      var g = l.some(function (x) { return x.back; }); if (!l.length && !l.bad.length && !hand) return;
      var d = bar((n ? '<b>원본에 없는 내용이 ' + n + '일 있어요.</b> ' + (g ? '앱에서 저장한 뒤 PC의 옛 파일이 덮어쓴 것 같아요. ' : '') + '<button class="wr-lk" data-mv="1" style="text-decoration:underline;color:#ffd27a;font-weight:700">보고 원본에 넣기</button>' : hand ? '사본과 비교해 보니, 원본에 빠진 내용이 없어요.' : '') + (l.bad.length ? '<br>읽지 못한 파일: ' + E(l.bad.join(', ')) : '') +
        (hand ? '<div class="wr-in">' + l.info.map(function (f) { var u = f.by.user && f.by.user.displayName, ap = f.by.application && f.by.application.displayName; return E(f.key) + '<br><small>원드라이브에서 고친 때: ' + when(f.at) + (ap ? ' · ' + E(ap) : '') + (u ? ' · ' + E(u) : '') + '</small>'; }).join('<br>') + '</div>' : ''));
      var b = d && d.querySelector('[data-mv]'); if (b) b.onclick = function (e) { e.stopPropagation(); pickMove(l); };
    } catch (e) { left0 = null; console.warn(e); var d2 = bar('원본과 사본을 비교하지 못했어요. ' + E(say(e)) + ' <button class="wr-lk" style="text-decoration:underline">다시</button>'); if (d2) d2.querySelector('button').onclick = function (e) { e.stopPropagation(); look2(true); }; }
  }
  function sig(l) { return l.map(function (x) { return x.dk + x.f + x.u.length; }).join(); }
  async function pickMove(l) {
    if (busy) return; var cutt = function (t) { t = t.replace(/\s+/g, ' ').trim(); return t.length > 70 ? t.slice(0, 70) + '…' : t; }, last = '', h = l.map(function (x, i) { var p = ymd(x.dk), t = x.dk !== last ? '<div class="wr-md">' + p[0] + '년 ' + p[1] + '월 ' + p[2] + '일 ' + '월화수목금토일'.charAt(wd(x.dk)) + '</div>' : ''; last = x.dk; return t + '<label class="wr-mi"><input type="checkbox" data-n="' + i + '"' + (x.on ? ' checked' : '') + '><span><b>' + FN[x.f] + '</b> ' + E(cutt(x.u)) + (x.w.trim() ? '<small>지금 원본: ' + E(cutt(x.w)) + '</small>' : '') + '</span></label>'; }).join('');
    var on = l.map(function (x) { return x.on; }), t = setTimeout(function () { P.querySelectorAll('.wr-ask [data-n]').forEach(function (c) { c.onchange = function () { on[+c.dataset.n] = c.checked; }; }); });
    var q = await ask('<b>원본에 없는 내용</b><br><span style="font-size:13.5px;color:#999">체크한 것만 원본에 넣어요. 원본에 이미 다른 내용이 있으면 체크를 꺼 두었어요. 체크하면 원본 내용이 이것으로 바뀌어요.</span><div class="wr-ml">' + h + '</div>', ['체크한 것 원본에 넣기', '나중에 하기', '안 옮기고 다시 묻지 않기']);
    if (q === 2) { put(NO, { n: sig(l) }); put(LG2, {}); var g = P.querySelector('.wr-mv'); if (g) g.remove(); return; } if (q !== 0) return; var go = l.filter(function (_, i) { return on[i]; }); if (!go.length) return toast('체크한 것이 없어요');
    busy = true; keep(); var body = P.querySelector('.wr-body'), mb = P.querySelector('.wr-mv'); body.style.pointerEvents = 'none'; if (mb) mb.textContent = '원본에 넣는 중…'; var ok = false, dn = {};
    try {
      var g2 = {}; go.forEach(function (x) { var k = x.k + x.y; (g2[k] = g2[k] || { k: x.k, y: x.y, d: {} }).d[x.dk] = Object.assign(g2[k].d[x.dk] || {}, (function () { var o = {}; o[x.f] = x; return o; })()); });
      for (var k in g2) {
        var o = await load(g2[k].k, g2[k].y), K = KIND[o.k], days = Object.keys(g2[k].d).map(function (dk) { var c = {}, p = ymd(dk), nw = K.read(o.doc, p[0], p[1], p[2]); Object.keys(g2[k].d[dk]).forEach(function (f) { var x = g2[k].d[dk][f]; if (!same(nw[o.k === 'm' ? f.slice(1) : f], x.was) && !same(nw[o.k === 'm' ? f.slice(1) : f], x.v)) throw new Error('CHANGED'); c[f] = x.v; }); return [dk, c]; });
        await storeAll(o, days); days.forEach(function (d) { dn[d[0]] = 1; var w = {}, n = {}; Object.keys(d[1]).forEach(function (f) { w[f] = g2[k].d[d[0]][f].was; n[f] = d[1][f]; }); logged(d[0], w, n); });
      }
      ok = true;
    } catch (e) { console.warn(e); left0 = null; await ask('<b>옮기지 못한 것이 있어요</b><br>' + E(say(e)) + '<br>사본은 그대로 있으니 다시 하면 돼요.', ['확인']); }
    busy = false; body.style.pointerEvents = ''; left0 = null;
    try { for (var dk in dn) { var y = ymd(dk)[0], z = await Promise.all([load('d', y), load('m', y)]); show(dk, view(z[0], z[1], dk)); } } catch (e) { console.warn(e); }
    if (ok) { toast(Object.keys(dn).length + '일을 원본에 옮겼어요'); } open(cur.dk);
  }
  function close(msg) { seq++; P.classList.remove('on'); var dk = cur.dk; if (msg) toast(msg); else if (draft(dk)) toast('저장하지 않은 내용은 보관해 뒀어요'); select(dk, true); }
  async function save() {
    if (busy || !cur.ready) return; var dk = cur.dk, y = ymd(dk)[0], b = P.querySelector('.wr-save'); rich.forEach(function (r) { r.sync(); });
    var hasDrink = MF.some(function (f) { return cur.ed[f].some(function (l) { return l.some(function (q) { return q[0] === 'drink'; }); }); });
    if (hasDrink && !C.symParse(cur.ed.left).some(function (x) { return x.s === 'ⓐ'; })) { var r = await ask('식단에 술이 있는데 <b>ⓐ</b> 표시가 꺼져 있어요.', ['ⓐ 켜고 저장', '그냥 저장', '돌아가기']); if (r === 2) return; if (r === 0) { cur.ed.left = C.symText([{ s: 'ⓐ', n: 1 }].concat(C.symParse(cur.ed.left))); syms(); keep(); } }
    busy = true; b.disabled = true; b.textContent = '저장 중'; P.querySelector('.wr-body').style.pointerEvents = 'none';
    var done = [];
    try {
      var a = await Promise.all([load('d', y), load('m', y)]), now = view(a[0], a[1], dk), all = DF.concat(MF);
      var mine = all.filter(function (f) { return !same(cur.ed[f], cur.base[f]); }), clash = mine.filter(function (f) { return !same(now[f], cur.base[f]) && !same(now[f], cur.ed[f]); });
      if (clash.length) {
        var c = await ask('그 사이 다른 곳에서 바뀐 칸이 있어요: <b>' + clash.map(function (f) { return FN[f]; }).filter(function (x, i, z) { return z.indexOf(x) === i; }).join(', ') + '</b>', ['여기 쓴 것으로 저장', '파일에 있는 것을 쓰기', '돌아가기']);
        if (c === 2) return; if (c === 1) { clash.forEach(function (f) { cur.ed[f] = copy(now[f]); }); mine = mine.filter(function (f) { return clash.indexOf(f) < 0; }); }
      }
      all.forEach(function (f) { if (mine.indexOf(f) < 0) cur.ed[f] = copy(now[f]); });
      for (var i = 0; i < 2; i++) {
        var ch = {}; (i ? MF : DF).forEach(function (f) { if (mine.indexOf(f) >= 0 && !same(cur.ed[f], now[f])) ch[f] = cur.ed[f]; });
        if (Object.keys(ch).length) { await store(a[i], dk, ch); done.push(KIND[a[i].k].ko); var w0 = {}; Object.keys(ch).forEach(function (f) { w0[f] = now[f]; }); logged(dk, w0, ch); left0 = null; }
        (i ? MF : DF).forEach(function (f) { cur.base[f] = copy(cur.ed[f]); }); keep();
      }
      show(dk, cur.ed); var od = C.fit(cur.ed.m0).over || C.fit(cur.ed.m1).over || C.fit(cur.ed.m2).over;
      close((COPY ? '사본에 저장했어요' : '저장했어요') + (od ? ' · 식단이 길어 칸이 늘어났어요' : ''));
    } catch (e) {
      console.warn(e); var lg = /LOGIN|NO_WRITE/.test(e.message), q = await ask('<b>저장하지 못했어요</b><br>' + E(say(e)) + (done.length ? '<br>' + done.join(', ') + '는 저장됐어요.' : '') + '<br>쓴 내용은 이 기기에 보관되어 있어요.', lg ? ['다시 로그인', '돌아가기'] : ['돌아가기']); if (lg && q === 0) OD.login();
    } finally { busy = false; if (P.classList.contains('on')) { b.textContent = '저장'; var bd = P.querySelector('.wr-body'); if (bd) bd.style.pointerEvents = ''; keep(); } }
  }
  /* 버튼을 눌러도 키보드가 내려가지 않게 */
  P.addEventListener('mousedown', function (e) { if (e.target.closest('.wr-bt button,.wr-sg button')) e.preventDefault(); });
  P.addEventListener('change', function (e) { if (e.target.type === 'date' && e.target.value && !busy) open(e.target.value); });
  P.addEventListener('click', function (e) {
    var b = e.target.closest('button'); if (!b || busy) return; var d = b.dataset, s, l, x;
    if (d.x === 'look') { P.querySelector('.wr-body').scrollTop = 0; return look2(true); } if (d.x === 'close') return close(); if (d.x === 'save') return save(); if (d.x === 'again') return open(cur.dk); if (d.x === 'login') return OD.login();
    if (d.k) return open(d.k); if (d.w) return open(move(cur.dk, +d.w));
    if (d.x === 'drop') { var a = get(DR); delete a[cur.dk]; put(DR, a); return open(cur.dk); }
    if (d.x === 'red') { cur.ed.red = !cur.ed.red; b.classList.toggle('on', cur.ed.red); b.textContent = cur.ed.red ? '빨간 날 ✓' : '빨간 날로 바꾸기'; return keep(); }
    if (d.run) { cur.ed.run = !cur.ed.run; syms(); return keep(); }
    if (d.s !== undefined || d.m !== undefined) {
      s = SY[d.s !== undefined ? d.s : d.m]; l = C.symParse(cur.ed[s[2]]); x = l.filter(function (q) { return q.s === s[0]; })[0];
      if (!x) { x = { s: s[0], n: 0 }; if (s[0] === 'ⓐ') l.unshift(x); else l.push(x); }
      x.n += d.s !== undefined ? 1 : -1; if (s[0] === 'ⓐ' && x.n > 1) x.n = 0; cur.ed[s[2]] = C.symText(l); if (same(C.symParse(cur.ed[s[2]]), C.symParse(cur.base[s[2]]))) cur.ed[s[2]] = cur.base[s[2]]; syms(); return keep();
    }
    if (d.b) { var i = +b.parentNode.dataset.c, ta = P.querySelectorAll('.wr-rich textarea')[i]; if (!rich[i].mark(d.b)) toast('먼저 글자를 쓰고 눌러 주세요'); if (document.activeElement !== ta) ta.focus({ preventScroll: true }); return; }
    if (d.t) { rich[+b.parentNode.dataset.g].fill(d.t, d.k2); b.parentNode.innerHTML = ''; }
  });
  window.addEventListener('resize', function () { if (P.classList.contains('on')) rich.forEach(function (r) { r.draw(); }); });
  window.PH_WRITE = { open: open };
})();
