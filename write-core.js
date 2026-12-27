/* =========================================================
   쓰기 1/2: 다이어리(엑셀 달력)와 식단(한글 표)을 읽고 고치는 부분
   - 화면이나 원드라이브와 상관없이 파일 내용만 다룸
   - 고치는 칸 말고는 원본 그대로 둠
   ========================================================= */
(function (root) {
  'use strict';
  var DAY = 864e5, W = '월화수목금토일';
  var U = function (y, m, d) { return Date.UTC(y, m - 1, d); }, dow = function (t) { return (new Date(t).getUTCDay() + 6) % 7; };
  var esc = function (s) { return String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  var plain = function (x) { return x.replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); };

  /* ── 기호: 셋까지는 늘어놓고 넷부터 X4 ── */
  function symParse(s) {
    var out = [], re = /([\u24b6-\u24ff]|[A-WYZ])(?:\s*[Xx×]\s*(\d+))?/g, m; s = String(s || '');
    while ((m = re.exec(s))) { var n = m[2] ? +m[2] : 1, p = out.filter(function (x) { return x.s === m[1]; })[0]; if (p) p.n += n; else out.push({ s: m[1], n: n }); }
    return out;
  }
  function symText(a) { return a.filter(function (x) { return x.n > 0; }).map(function (x) { return x.n > 3 ? x.s + 'X' + x.n : new Array(x.n + 1).join(x.s); }).join(''); }

  /* ── 공휴일 (음력 명절·대체공휴일 포함. 선거일·임시공휴일은 미리 알 수 없어 빠짐) ── */
  function lunar(y) {
    var f = new Intl.DateTimeFormat('en-u-ca-dangi', { timeZone: 'UTC', month: 'numeric', day: 'numeric' }), o = {};
    for (var t = U(y, 1, 1); t < U(y + 1, 1, 1); t += DAY) { var p = {}; f.formatToParts(new Date(t)).forEach(function (x) { p[x.type] = x.value; }); var k = p.month + '.' + p.day; if (k === '1.1' || k === '4.8' || k === '8.15') o[k] = t; }
    if (!o['1.1'] || !o['4.8'] || !o['8.15']) throw new Error('이 기기에서는 음력 명절을 계산할 수 없습니다'); return o;
  }
  function holidays(y) {
    var L = lunar(y), H = {}, sub = [], add = function (t, n) { (H[t] = H[t] || []).push(n); };
    add(U(y, 1, 1), '새해'); add(U(y, 6, 6), '현충일');
    [[3, 1, '3·1절'], [5, 1, '노동절'], [5, 5, '어린이날'], [7, 17, '제헌절'], [8, 15, '광복절'], [10, 3, '개천절'], [10, 9, '한글날'], [12, 25, '성탄절']].forEach(function (x) { var t = U(y, x[0], x[1]); add(t, x[2]); sub.push([t, x[2], 1]); });
    add(L['4.8'], '부처님오신날'); sub.push([L['4.8'], '부처님오신날', 1]);
    [['1.1', '설날'], ['8.15', '추석']].forEach(function (x) { for (var i = -1; i < 2; i++) { add(L[x[0]] + i * DAY, x[1]); sub.push([L[x[0]] + i * DAY, x[1], 0]); } });
    sub.sort(function (a, b) { return a[0] - b[0]; }).forEach(function (s) {
      var w = dow(s[0]), clash = H[s[0]].length > 1 && H[s[0]][0] !== s[1]; if (!(w === 6 || (s[2] && w === 5) || clash)) return;
      var t = s[0] + DAY; while (H[t] || dow(t) > 4) t += DAY; add(t, s[1] + ' 대체공휴일');
    });
    return H;
  }

  /* ── 엑셀 서식 ── */
  function parts(css, tag, one) { var m = css.match(new RegExp('<' + tag + '\\b[^>]*>([\\s\\S]*?)</' + tag + '>')); return m[1].match(new RegExp('<' + one + '\\b[^>]*?/>|<' + one + '\\b[^>]*>[\\s\\S]*?</' + one + '>', 'g')); }
  function push(css, tag, x) { return css.replace(new RegExp('<' + tag + '\\b([^>]*)>([\\s\\S]*?)</' + tag + '>'), function (_, a, b) { return '<' + tag + a.replace(/ count="(\d+)"/, function (_, n) { return ' count="' + (+n + 1) + '"'; }) + '>' + b + x + '</' + tag + '>'; }); }
  var RUN = /fgColor theme="7" tint="0\.79/;
  function look(css, id) {
    var xf = parts(css, 'cellXfs', 'xf')[+id], c = parts(css, 'fonts', 'font')[+xf.match(/fontId="(\d+)"/)[1]].match(/<color rgb="(\w+)"/);
    return { run: RUN.test(parts(css, 'fills', 'fill')[+xf.match(/fillId="(\d+)"/)[1]]), color: c ? c[1] : null };
  }
  /* 서식 하나를 바탕으로 운동 색이나 글자 색만 바꾼 서식. 이미 있으면 그것을 쓰고 없으면 뒤에 붙임 */
  function restyle(css, id, o) {
    var find = function (tag, one, x) { var a = parts(css, tag, one), i = a.indexOf(x); if (i < 0) { css = push(css, tag, x); i = a.length; } return i; };
    var xf = parts(css, 'cellXfs', 'xf')[+id];
    var set = function (k, v, ap) { xf = xf.replace(new RegExp(' ' + k + '="\\d+"'), ' ' + k + '="' + v + '"'); if (xf.indexOf(' ' + ap + '=') < 0) xf = xf.replace(/^<xf/, '<xf ' + ap + '="1"'); };
    if (o.run !== undefined) {
      var n = -1; parts(css, 'fills', 'fill').forEach(function (f, i) { if (RUN.test(f)) n = i; });
      if (o.run && n < 0) n = find('fills', 'fill', '<fill><patternFill patternType="solid"><fgColor theme="7" tint="0.79998168889431442"/><bgColor indexed="64"/></patternFill></fill>');
      set('fillId', o.run ? n : 0, 'applyFill');
    }
    if (o.color) { var f = parts(css, 'fonts', 'font')[+xf.match(/fontId="(\d+)"/)[1]].replace(/<color\b[^>]*\/>/, '<color rgb="' + o.color + '"/>'); set('fontId', find('fonts', 'font', f), 'applyFont'); }
    var norm = function (x) { return x.replace(/ apply\w+="\d"/g, '').replace(/^<xf/, '').split(' ').sort().join(); }, all = parts(css, 'cellXfs', 'xf');
    for (var i = 0; i < all.length; i++) if (norm(all[i]) === norm(xf)) return { css: css, id: String(i) };
    css = push(css, 'cellXfs', xf); return { css: css, id: String(all.length) };
  }

  /* ── 다이어리 ── */
  function dayCell(b, y, m, d) {
    var on = false, hit = [];
    b.rows.forEach(function (row) {
      row.cells.forEach(function (c) {
        if (c.v === null) return; var v = b.get(row.r, c.col), t = typeof v === 'string' && v.match(/^\s*(\d{4})년\s*(\d{1,2})월\s*$/);
        if (t) on = +t[1] === y && +t[2] === m; else if (on && v === d) hit.push({ r: row.r, c: c.col });
      });
    });
    if (hit.length !== 1) throw new Error('다이어리에서 ' + y + '년 ' + m + '월 ' + d + '일 칸을 찾지 못했습니다');
    if (hit[0].c !== 2 + dow(U(y, m, d)) * 3) throw new Error('다이어리의 요일이 맞지 않습니다');
    return hit[0];
  }
  var STY = 'xl/styles.xml';
  async function openDiary(buf) { var b = await root.MV.Book.open(buf, root.JSZip); b.css = await b.zip.file(STY).async('string'); return b; }
  function readDiary(b, y, m, d) {
    var p = dayCell(b, y, m, d), s = function (r, c) { var v = b.get(r, c); return v === null ? '' : String(v); }, k = look(b.css, b.cell(p.r, p.c).s);
    return { text: s(p.r + 1, p.c), left: s(p.r, p.c + 1), right: s(p.r, p.c + 2), run: k.run, red: k.color === 'FFFF0000' };
  }
  /* o에 있는 것만 바꿈 */
  async function writeDiary(buf, y, m, d, o) {
    var b = await openDiary(buf), p = dayCell(b, y, m, d), c = b.cell(p.r, p.c), q, css = b.css;
    if (o.text !== undefined) b.set(p.r + 1, p.c, o.text);
    if (o.left !== undefined) b.set(p.r, p.c + 1, o.left);
    if (o.right !== undefined) b.set(p.r, p.c + 2, o.right);
    if (o.run !== undefined) { q = restyle(css, c.s, { run: o.run }); css = q.css; c.s = q.id; }
    if (o.red !== undefined && p.c !== 20) { q = restyle(css, c.s, { color: o.red ? 'FFFF0000' : p.c === 17 ? 'FF315F97' : 'FF000000' }); css = q.css; c.s = q.id; }
    if (css !== b.css) b.zip.file(STY, css);
    return b.save();
  }
  async function newDiary(buf, y) {
    var b = await openDiary(buf), css = b.css, H = holidays(y), heads = [], mg = '';
    b.rows.forEach(function (r) { if (b.get(r.r, 2) === '월' && b.get(r.r, 20) === '일') heads.push(r.r); });
    if (heads.length !== 12) throw new Error('다이어리 틀에서 열두 달을 찾지 못했습니다');
    var fid = parts(css, 'cellXfs', 'xf')[+b.cell(heads[0] + 1, 5).s].match(/fontId="(\d+)"/)[1], n = String(parts(css, 'cellXfs', 'xf').length);
    css = push(css, 'cellXfs', '<xf numFmtId="0" fontId="' + fid + '" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>');
    heads.forEach(function (h, i) {
      var m = i + 1, last = new Date(U(y, m, 1) + 31 * DAY); last = 31 - (last.getUTCMonth() === m % 12 ? last.getUTCDate() - 1 : 0); var off = dow(U(y, m, 1));
      b.set(h - 2, 2, y + '년 ' + m + '월', n); b.cell(h - 2, 3, true).s = n; b.cell(h - 2, 4, true).s = n; mg += '<mergeCell ref="B' + (h - 2) + ':D' + (h - 2) + '"/>';
      for (var d = 1; d <= last; d++) {
        var k = off + d - 1, w = Math.floor(k / 7), r = h + 1 + (w > 4 ? 0 : w) * 6, c = 2 + (k % 7) * 3;   // 여섯째 주는 첫 줄 빈칸에
        if (b.get(r, c) !== null) throw new Error('다이어리 틀의 날짜 칸이 비어 있지 않습니다');
        b.set(r, c, d); if (H[U(y, m, d)] && k % 7 !== 6) { var q = restyle(css, b.cell(r, c).s, { color: 'FFFF0000' }); css = q.css; b.cell(r, c).s = q.id; }
      }
    });
    b.post = b.post.replace(/<mergeCells count="(\d+)">/, function (_, x) { return '<mergeCells count="' + (+x + 12) + '">' + mg; });
    b.zip.file(STY, css); return b.save();
  }

  /* ── 식단: 줄 = [[종류, 글], …], 종류는 text(보통) place(볼드) drink(빨간 음영) ── */
  var SEC = 'Contents/section0.xml', HEAD = 'Contents/header.xml', MEAL = ['아침', '점심', '저녁'];
  function norm(lines) {
    var out = (lines || []).map(function (l) {
      var a = [], prev = null;
      l.forEach(function (q) { q[1].replace(/[\t\r\n]/g, ' ').split('').forEach(function (ch) { var k = /\s/.test(ch) && prev ? prev : q[0]; if (a.length && a[a.length - 1][0] === k) a[a.length - 1][1] += ch; else a.push([k, ch]); if (!/\s/.test(ch)) prev = k; }); });
      if (a.length) { var z = a[a.length - 1]; z[1] = z[1].replace(/\s+$/, ''); if (!z[1]) a.pop(); } return a;
    });
    while (out.length && !out[out.length - 1].length) out.pop(); while (out.length && !out[0].length) out.shift(); return out;
  }
  function tables(s) { return s.match(/<hp:tbl\b[\s\S]*?<\/hp:tbl>/g) || []; }
  function cellsOf(t) { return t.match(/<hp:tc\b[\s\S]*?<\/hp:tc>/g).map(function (x) { var a = x.match(/<hp:cellAddr colAddr="(\d+)" rowAddr="(\d+)"\/>/); return { x: x, c: +a[1], r: +a[2] }; }); }
  function label(t) { var x = new Date(t); return (x.getUTCMonth() + 1) + '/' + x.getUTCDate() + ' ' + W.charAt(dow(t)); }
  /* 그해 i번째 주 표의 빈 날짜 칸을 채움. 적혀 있는 날짜가 다르면 멈춤 */
  function dateRow(T, y, i) {
    var t0 = U(y, 1, 1) - dow(U(y, 1, 1)) * DAY + 7 * DAY * i;
    return T.replace(/<hp:tc\b[\s\S]*?<\/hp:tc>/g, function (tc) {
      var a = tc.match(/<hp:cellAddr colAddr="(\d+)" rowAddr="(\d+)"\/>/); if (a[2] !== '0' || a[1] === '0') return tc;
      var t = t0 + (a[1] - 1) * DAY, now = plain(tc).replace(/\s+/g, ' ').trim(); if (new Date(t).getUTCFullYear() !== y) return tc;
      if (now) { if (now.replace(/ /g, '') !== label(t).replace(/ /g, '')) throw new Error('식단표의 날짜 순서가 다릅니다 (' + now + ')'); return tc; }
      return tc.replace(/<hp:run charPrIDRef="(\d+)"(?:\/>|>\s*(?:<hp:t\/>|<hp:t><\/hp:t>)?\s*<\/hp:run>)/, '<hp:run charPrIDRef="$1"><hp:t>' + label(t) + '</hp:t></hp:run>');
    });
  }
  function weeks(y) { return Math.ceil((U(y + 1, 1, 1) - U(y, 1, 1) + dow(U(y, 1, 1)) * DAY) / DAY / 7); }
  function spot(s, y, m, d) {
    var ts = tables(s), i = Math.floor((U(y, m, d) - U(y, 1, 1) + dow(U(y, 1, 1)) * DAY) / DAY / 7), T = ts[i];
    if (!T) throw new Error('식단표에 ' + m + '월 ' + d + '일이 들어갈 표가 없습니다');
    var N = dateRow(T, y, i), all = cellsOf(N), col = 1 + dow(U(y, m, d)), o = { i: i, T: N };
    var head = all.filter(function (x) { return x.r === 0 && x.c === col; })[0]; if (plain(head.x).replace(/\s/g, '') !== label(U(y, m, d)).replace(' ', '')) throw new Error('식단표에서 ' + m + '월 ' + d + '일을 찾지 못했습니다');
    o.cells = MEAL.map(function (n) { var h = all.filter(function (x) { return x.c === 0 && plain(x.x).replace(/\s/g, '') === n; })[0]; return all.filter(function (x) { return x.c === col && x.r === h.r; })[0].x; });
    return o;
  }
  async function openMeal(buf) { var zip = await root.JSZip.loadAsync(buf); return { zip: zip, s: await zip.file(SEC).async('string'), head: await zip.file(HEAD).async('string') }; }
  function readMeal(z, y, m, d) {
    var kind = {}; (z.head.match(/<hh:charPr\b[\s\S]*?<\/hh:charPr>/g) || []).forEach(function (x) { var sh = x.match(/shadeColor="([^"]*)"/); kind[x.match(/ id="(\d+)"/)[1]] = sh && !/^(none|#ffffff)$/i.test(sh[1]) ? 'drink' : x.indexOf('<hh:bold/>') > 0 ? 'place' : 'text'; });
    return spot(z.s, y, m, d).cells.map(function (tc) {
      return norm((tc.match(/<hp:p\b[\s\S]*?<\/hp:p>/g) || []).map(function (p) {
        var out = [], re = /<hp:run\b[^>]*?charPrIDRef="(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/hp:run>)/g, r;
        while ((r = re.exec(p))) { var t = ((r[2] || '').match(/<hp:t>[\s\S]*?<\/hp:t>/g) || []).map(function (x) { return plain(x.replace(/<hp:(?:fwSpace|nbSpace|tab|lineBreak)\b[^>]*>/g, ' ')); }).join(''); if (t) out.push([kind[r[1]] || 'text', t]); }
        return out;
      }));
    });
  }
  /* 글자 모양(크기·볼드·음영)을 찾고 없으면 뒤에 만듦 */
  function shape(head, base, kind, h) {
    var all = head.match(/<hh:charPr\b[\s\S]*?<\/hh:charPr>/g), nid = function (x) { return x.replace(/ id="\d+"/, ''); };
    var w = all.filter(function (x) { return x.indexOf(' id="' + base + '"') > 0; })[0].replace(/ height="\d+"/, ' height="' + h + '"').replace(/shadeColor="[^"]*"/, 'shadeColor="' + (kind === 'drink' ? '#FF0000' : 'none') + '"').replace('<hh:bold/>', '');
    if (kind === 'place') w = w.replace('<hh:underline', '<hh:bold/><hh:underline');
    var f = all.filter(function (x) { return nid(x) === nid(w); })[0]; if (f) return { head: head, id: f.match(/ id="(\d+)"/)[1] };
    var id = String(Math.max.apply(null, all.map(function (x) { return +x.match(/ id="(\d+)"/)[1]; })) + 1);
    return { id: id, head: head.replace(/<hh:charProperties itemCnt="(\d+)">([\s\S]*?)<\/hh:charProperties>/, function (_, c, x) { return '<hh:charProperties itemCnt="' + (+c + 1) + '">' + x + w.replace(/ id="\d+"/, ' id="' + id + '"') + '</hh:charProperties>'; }) };
  }
  /* 줄 수 세기: 나눔고딕 글자 폭(1/1000), 띄어쓰기는 한글처럼 반 칸. 2026년 칸 1,113개로 맞춰 봄(99.4% 일치) */
  var WD = [424, 430, 606, 606, 1090, 727, 303, 363, 363, 606, 654, 303, 363, 303, 375, 606, 606, 606, 606, 606, 606, 606, 606, 606, 606, 303, 303, 547, 654, 547, 545, 872, 727, 606, 672, 727, 576, 503, 797, 727, 242, 363, 641, 484, 969, 727, 787, 577, 787, 622, 545, 545, 727, 666, 1029, 666, 666, 545, 363, 375, 363, 654, 545, 491, 545, 606, 484, 606, 545, 363, 606, 606, 242, 269, 520, 242, 908, 606, 606, 606, 606, 363, 424, 363, 606, 484, 848, 510, 464, 484, 303, 242, 303, 654];
  function wide(s) { var n = 0; for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); n += c === 32 ? 500 : c > 32 && c < 127 ? WD[c - 33] : 940; } return n; }
  function count(text, h) {
    var B = 9400, n = 1, x = 0; (text.match(/\S+\s*|\s+/g) || []).forEach(function (w) {
      var a = wide(w.replace(/\s+$/, '')) * h / 1000, b = wide(w) * h / 1000; if (x && x + a > B) { n++; x = 0; } while (a > B) { n++; a -= B; b -= B; } x += b;
    }); return n;
  }
  function fit(lines) {
    var z = [[900, 10], [800, 11], [700, 13]];
    for (var i = 0; i < 3; i++) { var n = lines.reduce(function (a, l) { return a + count(l.map(function (q) { return q[1]; }).join(''), z[i][0]); }, 0); if (n <= z[i][1]) return { h: z[i][0], over: false }; }
    return { h: 700, over: true };
  }
  function pack(zip) {
    ['mimetype', 'version.xml', 'Preview/PrvImage.png'].forEach(function (n) { if (zip.files[n]) zip.files[n].options.compression = 'STORE'; });
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/hwp+zip' });
  }
  /* o = {0: 줄들, 1: …, 2: …}에 있는 끼니만 바꿈 */
  async function writeMeal(buf, y, m, d, o) {
    var z = await openMeal(buf), p = spot(z.s, y, m, d), T = p.T, head = z.head;
    Object.keys(o).forEach(function (k) {
      var lines = norm(o[k]), tc = p.cells[k], ph = tc.match(/<hp:p\b[^>]*>/)[0], base = tc.match(/charPrIDRef="(\d+)"/)[1], h = fit(lines).h, ids = {};
      var id = function (kind) { if (!ids[kind]) { var q = shape(head, base, kind, h); head = q.head; ids[kind] = q.id; } return ids[kind]; };
      /* 줄 위치 정보(linesegarray)는 빼서 한글이 열 때 다시 계산하게 함 */
      var ps = (lines.length ? lines : [[]]).map(function (l, i) {
        return (i ? ph.replace(/ id="\d+"/, ' id="0"').replace('pageBreak="1"', 'pageBreak="0"') : ph) + (l.length ? l.map(function (q) { return '<hp:run charPrIDRef="' + id(q[0]) + '"><hp:t>' + esc(q[1]) + '</hp:t></hp:run>'; }).join('') : '<hp:run charPrIDRef="' + id('text') + '"/>') + '</hp:p>';
      }).join('');
      var nw = tc.replace(/(<hp:subList\b[^>]*>)[\s\S]*(<\/hp:subList>)/, function (_, a, b) { return a + ps + b; });
      if (T.split(tc).length !== 2) throw new Error('식단 칸을 하나로 정하지 못했습니다'); T = T.split(tc).join(nw);
    });
    var i = 0; z.s = z.s.replace(/<hp:tbl\b[\s\S]*?<\/hp:tbl>/g, function (x) { return i++ === p.i ? T : x; });
    z.zip.file(SEC, z.s); if (head !== z.head) z.zip.file(HEAD, head); return pack(z.zip);
  }
  async function newMeal(buf, y) {
    var z = await openMeal(buf), i = 0, n = weeks(y);
    if (tables(z.s).length < n) throw new Error('식단표 틀에 표가 ' + n + '개 필요합니다');
    z.s = z.s.replace(/<hp:tbl\b[\s\S]*?<\/hp:tbl>/g, function (T) { return i < n ? dateRow(T, y, i++) : T; }); z.zip.file(SEC, z.s); return pack(z.zip);
  }

  root.PH_CORE = { symParse: symParse, symText: symText, holidays: holidays, openDiary: openDiary, readDiary: readDiary, writeDiary: writeDiary, newDiary: newDiary, openMeal: openMeal, readMeal: readMeal, writeMeal: writeMeal, newMeal: newMeal, norm: norm, fit: fit };
})(typeof window !== 'undefined' ? window : globalThis);
