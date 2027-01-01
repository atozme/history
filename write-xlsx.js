/* 엑셀 파일을 고치는 부분. 바꿀 칸만 바꾸고 글꼴·색·너비는 원래 파일 그대로 둡니다. */
(function (root) {
  'use strict';
  var DOW = '월화수목금토일';
  function colNum(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n; }
  function colName(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
  function esc(s) { return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function unesc(s) {
    return s.replace(/&#x([0-9a-f]+);/gi, function (_, h) { return String.fromCodePoint(parseInt(h, 16)); }).replace(/&#(\d+);/g, function (_, d) { return String.fromCodePoint(+d); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function sq(s) { return String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, '').toUpperCase(); }
  function titleKey(s) { return String(s || '').normalize('NFC').replace(/\((더빙|자막)\)/g, '').replace(/[^0-9A-Za-z가-힣ㄱ-ㅎ]/g, '').toUpperCase(); }

  /* ── 수식 안의 칸 주소 옮기기 ── */
  var REF = /(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?/g;
  function mapRefs(f, fn) {
    return f.replace(REF, function (all, d1, c1, e1, r1, d2, c2, e2, r2) {
      var o = { d1: d1, c1: c1, e1: e1, r1: +r1, d2: d2, c2: c2, e2: e2, r2: r2 === undefined ? null : +r2 };
      fn(o);
      return o.d1 + o.c1 + o.e1 + o.r1 + (o.r2 === null ? '' : ':' + o.d2 + o.c2 + o.e2 + o.r2);
    });
  }
  function translate(f, dr, dc) {
    return mapRefs(f, function (o) {
      if (!o.e1) o.r1 += dr;
      if (!o.d1) o.c1 = colName(colNum(o.c1) + dc);
      if (o.r2 !== null) { if (!o.e2) o.r2 += dr; if (!o.d2) o.c2 = colName(colNum(o.c2) + dc); }
    });
  }

  /* ── 파일 하나 ── */
  function Book() {}
  Book.open = async function (buf, JSZip) {
    var b = new Book();
    b.zip = await JSZip.loadAsync(buf);
    var wb = await b.zip.file('xl/workbook.xml').async('string');
    var rels = await b.zip.file('xl/_rels/workbook.xml.rels').async('string');
    var rid = wb.match(/<sheet\b[^>]*r:id="([^"]+)"/)[1];
    var rel = (rels.match(/<Relationship\b[^>]*>/g) || []).filter(function (x) { return x.indexOf('Id="' + rid + '"') >= 0; })[0];
    var tg = rel.match(/Target="([^"]+)"/)[1];
    b.path = tg.charAt(0) === '/' ? tg.slice(1) : 'xl/' + tg;
    b.wb = wb; b.rels = rels;
    b.parseSst(await b.zip.file('xl/sharedStrings.xml').async('string'));
    b.parseSheet(await b.zip.file(b.path).async('string'));
    return b;
  };
  Book.prototype.parseSst = function (x) {
    var i = x.search(/<si[\s>\/]/), j = x.lastIndexOf('</sst>');
    if (i < 0) i = j;
    this.sstHead = x.slice(0, i); this.sstTail = x.slice(j);
    this.sst = x.slice(i, j).match(/<si\b[^>]*?(?:\/>|>[\s\S]*?<\/si>)/g) || [];
  };
  Book.prototype.str = function (i) {
    var s = (this.sst[i] || '').replace(/<rPh\b[\s\S]*?<\/rPh>/g, ''), out = '', m, re = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g;
    while ((m = re.exec(s))) out += m[1] || '';
    return unesc(out).replace(/\r\n/g, '\n');
  };
  Book.prototype.parseSheet = function (x) {
    var a = x.indexOf('<sheetData>'), b = x.indexOf('</sheetData>');
    if (a < 0 || b < 0) throw new Error('엑셀 시트를 읽지 못했습니다');
    this.pre = x.slice(0, a + 11); this.post = x.slice(b);
    this.rows = [];
    var body = x.slice(a + 11, b), re = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, m, shared = {};
    while ((m = re.exec(body))) {
      var row = { r: +m[1].match(/\br="(\d+)"/)[1], attrs: m[1].replace(/\s*\br="\d+"/, ''), cells: [] };
      var cr = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, k;
      while ((k = cr.exec(m[2] || ''))) {
        var at = k[1], ref = at.match(/\br="([A-Z]+)\d+"/)[1], t = at.match(/\bt="(\w+)"/), s = at.match(/\bs="(\d+)"/), inner = k[2] || '';
        var c = { col: colNum(ref), t: t ? t[1] : null, s: s ? s[1] : null, f: null, v: null, extra: null };
        var v = inner.match(/<v>([\s\S]*?)<\/v>/); if (v) c.v = v[1];
        if (c.t === 'inlineStr') c.extra = inner;
        var f = inner.match(/<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/);
        if (f) {
          var si = /t="shared"/.test(f[1]) && f[1].match(/si="(\d+)"/);
          if (si) {
            if (f[2]) { shared[si[1]] = { f: unesc(f[2]), r: row.r, c: c.col }; c.f = unesc(f[2]); }
            else { var q = shared[si[1]]; c.f = translate(q.f, row.r - q.r, c.col - q.c); }
          } else if (/t="(array|dataTable)"/.test(f[1])) throw new Error('이 엑셀에는 앱이 다룰 수 없는 배열 수식이 있습니다');
          else c.f = unesc(f[2] || '');
        }
        row.cells.push(c);
      }
      this.rows.push(row);
    }
  };
  Book.prototype.row = function (r) { for (var i = 0; i < this.rows.length; i++) if (this.rows[i].r === r) return this.rows[i]; return null; };
  Book.prototype.cell = function (r, c, make) {
    var row = this.row(r);
    if (!row) { if (!make) return null; row = { r: r, attrs: '', cells: [] }; this.rows.push(row); this.rows.sort(function (a, b) { return a.r - b.r; }); }
    for (var i = 0; i < row.cells.length; i++) if (row.cells[i].col === c) return row.cells[i];
    if (!make) return null;
    var n = { col: c, t: null, s: null, f: null, v: null, extra: null };
    row.cells.push(n); row.cells.sort(function (a, b) { return a.col - b.col; });
    return n;
  };
  Book.prototype.get = function (r, c) {
    var x = this.cell(r, c); if (!x) return null;
    if (x.f !== null) return this.calc(r, c);
    if (x.t === 's') return x.v === null ? null : this.str(+x.v);
    if (x.t === 'inlineStr') { var ot = '', mt, rt = /<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g, src = x.extra.replace(/<rPh\b[\s\S]*?<\/rPh>/g, ''); while ((mt = rt.exec(src))) ot += mt[1] || ''; return unesc(ot); }
    if (x.t === 'str') return x.v === null ? null : unesc(x.v);
    return x.v === null ? null : Number(x.v);
  };
  Book.prototype.set = function (r, c, val, style) {
    var x = this.cell(r, c, true);
    x.f = null; x.extra = null;
    if (style !== undefined && style !== null) x.s = style;
    if (val === null || val === undefined || val === '') { x.t = null; x.v = null; }
    else if (typeof val === 'number') { x.t = null; x.v = String(val); }
    else { this.sst.push('<si><t xml:space="preserve">' + esc(val) + '</t></si>'); x.t = 's'; x.v = String(this.sst.length - 1); }
  };
  Book.prototype.lastRow = function () { return this.rows.length ? this.rows[this.rows.length - 1].r : 0; };
  Book.prototype.find = function (text) {
    var k = sq(text);
    for (var i = 0; i < this.rows.length; i++) for (var j = 0; j < this.rows[i].cells.length; j++) {
      var c = this.rows[i].cells[j];
      if (c.t === 's' && c.v !== null && sq(this.str(+c.v)) === k) return { r: this.rows[i].r, c: c.col };
    }
    return null;
  };
  Book.prototype.eachFormula = function (fn) { this.rows.forEach(function (row) { row.cells.forEach(function (c) { if (c.f !== null) c.f = fn(c.f, row.r, c.col); }); }); };
  Book.prototype.moveMerges = function (fn) {
    this.post = this.post.replace(/<sortState\b[\s\S]*?<\/sortState>/, '').replace(/<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"\/>/g, function (_, a, r1, b, r2) { return '<mergeCell ref="' + a + fn(+r1) + ':' + b + fn(+r2) + '"/>'; });
  };
  /* n번째 줄 앞에 한 줄 끼우기. 바로 위 줄(tpl)의 모양을 따라감 */
  Book.prototype.insertRow = function (n, tpl) {
    var src = this.row(tpl === undefined ? n - 1 : tpl), attrs = src ? src.attrs : '', tr = src ? src.r : n;
    var copy = src ? src.cells.map(function (c) { return { col: c.col, t: null, s: c.s, f: c.f, v: null, extra: null }; }) : [];
    var mv = function (r) { return r >= n ? r + 1 : r; };
    this.rows.forEach(function (x) { x.r = mv(x.r); });
    this.eachFormula(function (f) {
      return mapRefs(f, function (o) {
        if (o.r2 !== null && o.r1 < o.r2 && o.r2 === n - 1) { o.r1 = mv(o.r1); o.r2 = n; }   // 표 끝에 붙으면 합계 범위도 늘림
        else { o.r1 = mv(o.r1); if (o.r2 !== null) o.r2 = mv(o.r2); }
      });
    });
    this.moveMerges(mv);
    copy.forEach(function (c) { if (c.f !== null) c.f = mapRefs(c.f, function (o) {   // 같은 줄을 가리키는 수식은 새 줄로
      if (!o.e1 && o.r1 === tr) o.r1 = n; if (o.r2 !== null && !o.e2 && o.r2 === tr) o.r2 = n; }); });
    this.rows.push({ r: n, attrs: attrs, cells: copy });
    this.rows.sort(function (a, b) { return a.r - b.r; });
  };
  Book.prototype.deleteRow = function (n) {
    var mv = function (r) { return r > n ? r - 1 : r; };
    this.rows = this.rows.filter(function (x) { return x.r !== n; });
    this.rows.forEach(function (x) { x.r = mv(x.r); });
    this.eachFormula(function (f) { return mapRefs(f, function (o) { o.r1 = mv(o.r1); if (o.r2 !== null) o.r2 = o.r2 >= n ? o.r2 - 1 : o.r2; }); });
    this.moveMerges(mv);
  };
  /* 합계(SUM)와 순위(RANK) 계산 */
  Book.prototype.calc = function (r, c) {
    var self = this, x = this.cell(r, c), m;
    var num = function (rr, cc) { var v = self.get(rr, cc); return typeof v === 'number' && !isNaN(v) ? v : null; };
    var range = function (a) {
      var q = a.replace(/\$/g, '').match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/), out = [];
      for (var i = +q[2]; i <= +q[4]; i++) for (var j = colNum(q[1]); j <= colNum(q[3]); j++) { var v = num(i, j); if (v !== null) out.push(v); }
      return out;
    };
    if ((m = x.f.match(/^SUM\((\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)\)$/i))) return range(m[1]).reduce(function (a, b) { return a + b; }, 0);
    if ((m = x.f.match(/^RANK\(\$?([A-Z]+)\$?(\d+),(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)\)$/i))) {
      var v = num(+m[2], colNum(m[1])); return 1 + range(m[3]).filter(function (y) { return y > v; }).length;
    }
    return x.v === null ? null : Number(x.v);
  };
  /* 엑셀이 파일 안에 남긴 공동 편집 기록 번호를 지움. 내용은 바뀌었는데 번호가 옛것이면 엑셀과 원드라이브가 헷갈릴 수 있음.
     고친 시각도 지금으로 맞추고, 엑셀 파일에는 원래 없는 빈 폴더 항목도 뺌 */
  async function clean2(zip) {
    var f = zip.file('xl/workbook.xml'), t; if (f) { t = await f.async('string'); zip.file('xl/workbook.xml', t.replace(/<(\w+:)?revisionPtr\b[^>]*?(\/>|>[\s\S]*?<\/\1revisionPtr>)/g, '')); }
    f = zip.file('docProps/core.xml'); if (f) { t = await f.async('string'); zip.file('docProps/core.xml', t.replace(/(<dcterms:modified\b[^>]*>)[^<]*(<\/dcterms:modified>)/, '$1' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '$2')); }
    Object.keys(zip.files).forEach(function (k) { if (zip.files[k].dir) delete zip.files[k]; });
  }
  Book.prototype.save = async function () {
    var self = this, maxC = 1, minC = 999, vals = [];
    this.rows.forEach(function (row) { row.cells.forEach(function (c) { if (c.f !== null) vals.push([c, self.calc(row.r, c.col)]); }); });
    vals.forEach(function (p) { p[0].v = p[1] === null ? null : String(p[1]); p[0].t = null; });
    var body = this.rows.map(function (row) {
      var cs = row.cells.map(function (c) {
        maxC = Math.max(maxC, c.col); minC = Math.min(minC, c.col);
        var h = '<c r="' + colName(c.col) + row.r + '"' + (c.s !== null ? ' s="' + c.s + '"' : '') + (c.t ? ' t="' + c.t + '"' : '');
        if (c.extra) return h + '>' + c.extra + '</c>';
        var inn = (c.f !== null ? '<f>' + esc(c.f) + '</f>' : '') + (c.v !== null ? '<v>' + c.v + '</v>' : '');
        return inn ? h + '>' + inn + '</c>' : h + '/>';
      }).join('');
      return '<row r="' + row.r + '"' + (row.attrs ? ' ' + row.attrs.trim() : '') + (cs ? '>' + cs + '</row>' : '/>');
    }).join('');
    var pre = this.pre.replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="' + colName(minC) + this.rows[0].r + ':' + colName(maxC) + this.lastRow() + '"/>');
    this.zip.file(this.path, pre + body + this.post);
    this.zip.file('xl/sharedStrings.xml', this.sstHead.replace(/ (count|uniqueCount)="\d+"/g, '') + this.sst.join('') + this.sstTail);
    if (this.zip.file('xl/calcChain.xml')) {   // 계산 순서표는 엑셀이 열 때 다시 만듦
      this.zip.remove('xl/calcChain.xml');
      this.zip.file('xl/_rels/workbook.xml.rels', this.rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/g, ''));
      var ct = await this.zip.file('[Content_Types].xml').async('string');
      this.zip.file('[Content_Types].xml', ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/g, ''));
    }
    if (vals.length) this.zip.file('xl/workbook.xml', this.wb.replace(/<calcPr\b([^>]*?)\/>/, function (a, at) { return /fullCalcOnLoad/.test(at) ? a : '<calcPr' + at + ' fullCalcOnLoad="1"/>'; }));
    await clean2(this.zip); return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };
  Book.prototype.header = function () { var h = {}, self = this; (this.row(1) || { cells: [] }).cells.forEach(function (c) { var v = self.get(1, c.col); if (v) h[sq(v)] = c.col; }); return h; };
  /* 최근 줄들에서 가장 많이 쓴 모양 */
  Book.prototype.usualStyle = function (last, col, test) {
    var n = {}, best = null, seen = 0;
    for (var r = last; r > 1 && seen < 12; r--) { var c = this.cell(r, col); if (!c || c.s === null || (test && !test(c))) continue; seen++; n[c.s] = (n[c.s] || 0) + 1; if (best === null || n[c.s] > n[best]) best = c.s; }
    return best;
  };

  /* ── 날짜와 시간 ── */
  function parts(d) { var m = d.split('-'); return { y: +m[0], m: +m[1], d: +m[2] }; }
  function dowIdx(d) { var p = parts(d); return (new Date(Date.UTC(p.y, p.m - 1, p.d)).getUTCDay() + 6) % 7; }
  function logDate(d) { return d.replace(/-/g, '') + DOW[dowIdx(d)]; }
  function listDate(d) { var p = parts(d); return p.m + '월 ' + p.d + '일'; }
  function parseLogDate(s) { var m = String(s || '').match(/^(\d{4})(\d\d)(\d\d)/) || String(s || '').match(/^(\d{4})년\s*(\d+)월\s*(\d+)일/); return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : null; }
  function parseTime(s) {
    s = String(s || '').trim(); if (!s) return null;
    var pm = /오후|저녁|밤/.test(s), m, h, n = 0;
    if ((m = s.match(/(\d{1,2})\s*[시:]\s*(\d{1,2})?/))) { h = +m[1]; n = +(m[2] || 0); if (/시\s*반/.test(s)) n = 30; }
    else if ((m = s.match(/^\D*(\d{1,4})\D*$/))) { h = m[1].length <= 2 ? +m[1] : Math.floor(+m[1] / 100); n = m[1].length <= 2 ? 0 : +m[1] % 100; }
    else return null;
    if (pm && h < 12) h += 12;
    return h > 29 || n > 59 ? null : { h: h, m: n };
  }
  function cellMinutes(v) { if (typeof v === 'number') return Math.round(v * 1440); var t = parseTime(v); return t ? t.h * 60 + t.m : null; }

  /* ── 극장영화관람일지 ── */
  function logCols(b) {
    var h = b.header(), c = { no: h['순번'] || h['번호'], date: h['날짜'], title: h['영화명'], theater: h['극장명'], who: h['동행'], time: h['시간대'], rate: h['평점'], review: h['단평'] || h['리뷰'] };
    for (var k in c) if (!c[k]) throw new Error('일지의 제목 줄이 예상과 다릅니다 (' + k + ')');
    return c;
  }
  function logLast(b, c) { for (var r = b.lastRow(); r > 1; r--) if (b.get(r, c.title) !== null) return r; return 1; }
  function logAdd(b, rec) {
    var c = logCols(b), last = logLast(b, c), t = parseTime(rec.time), mins = t ? t.h * 60 + t.m : null, at = last + 1;
    while (at > 2) {
      var d = parseLogDate(b.get(at - 1, c.date)), pm = cellMinutes(b.get(at - 1, c.time));
      if (d === null || d < rec.date || (d === rec.date && (mins === null || pm === null || pm <= mins))) break;
      at--;
    }
    var isT = function (x) { return x.t === null && x.v !== null && x.v.indexOf('.') >= 0; }, st = {};
    for (var k in c) st[k] = b.usualStyle(last, c[k], k === 'time' ? isT : null);
    var no = (at > 2 ? Number(b.get(at - 1, c.no)) : Number(b.get(2, c.no)) - 1) + 1;
    b.insertRow(at, Math.max(2, at - 1));
    b.set(at, c.no, no, st.no); b.set(at, c.date, logDate(rec.date), st.date); b.set(at, c.title, rec.title, st.title);
    b.set(at, c.theater, rec.theater, st.theater); b.set(at, c.who, rec.who.join(', ') || '혼자', st.who);
    b.set(at, c.time, !t ? null : t.m === 0 ? t.h + '시' : (t.h * 60 + t.m) / 1440, st.time);   // 정각은 "19시", 나머지는 시간 값: 쓰시던 방식
    b.set(at, c.rate, rec.rate, st.rate); b.set(at, c.review, rec.review || null, st.review);
    for (var r = at + 1; r <= last + 1; r++) b.set(r, c.no, Number(b.get(r, c.no)) + 1);
    return { no: no, pushed: last + 1 - at };
  }
  function logFind(b, rec) {
    var c = logCols(b);
    for (var r = logLast(b, c); r > 1; r--) if (parseLogDate(b.get(r, c.date)) === rec.date && titleKey(b.get(r, c.title)) === titleKey(rec.title) && sq(b.get(r, c.theater)) === sq(rec.theater)) return r;
    return 0;
  }
  function logDel(b, rec) {
    var c = logCols(b), r = logFind(b, rec);
    if (!r) throw new Error('일지에서 「' + rec.title + '」을(를) 찾지 못했습니다. 엑셀에서 직접 고치신 기록이면 엑셀에서 수정해 주세요.');
    b.deleteRow(r);
    for (var i = r, last = logLast(b, c); i <= last; i++) b.set(i, c.no, Number(b.get(i, c.no)) - 1);
  }

  /* ── 연도별 감상 리스트 ── */
  function listCols(b) {
    var h = b.header(), c = { date: h['감상일'], title: h['영화명'], year: h['개봉연도'], via: h['감상방법'], rate: h['별점'], again: h['재감상'], review: h['단평'] };
    ['date', 'title', 'year', 'via', 'rate', 'again'].forEach(function (k) { if (!c[k]) throw new Error('감상 리스트의 제목 줄이 예상과 다릅니다 (' + k + ')'); });
    return c;
  }
  function listLast(b, c) { for (var r = b.lastRow(); r > 1; r--) if (b.get(r, c.title) !== null) return r; return 1; }
  function md(s) { var m = String(s || '').match(/(\d+)월\s*(\d+)일/); return m ? +m[1] * 100 + +m[2] : null; }
  function listAdd(b, rec) {
    var c = listCols(b), last = listLast(b, c), p = parts(rec.date), key = p.m * 100 + p.d, at = last + 1, st = {};
    while (at > 2) { var k0 = md(b.get(at - 1, c.date)); if (k0 === null || k0 <= key) break; at--; }
    for (var k in c) if (c[k]) st[k] = b.tplStyle && b.tplStyle[k] ? b.tplStyle[k] : b.usualStyle(last, c[k]);
    if (last === 1) { var nr = b.row(2) || { r: 2, attrs: '', cells: [] }; if (!b.row(2)) { nr.attrs = b.tplAttrs || ''; b.rows.push(nr); b.rows.sort(function (x, y) { return x.r - y.r; }); } }
    else b.insertRow(at, Math.max(2, at - 1));
    b.set(at, c.date, listDate(rec.date), st.date); b.set(at, c.title, rec.title, st.title); b.set(at, c.year, rec.year || null, st.year);
    b.set(at, c.via, rec.kind === 'theater' ? rec.theater : rec.via, st.via); b.set(at, c.rate, rec.rate, st.rate); b.set(at, c.again, rec.again ? '*' : null, st.again);
    if (c.review) b.set(at, c.review, rec.kind === 'home' ? rec.review || null : null, st.review);   // 극장 단평은 일지에만
    return { row: at, noReview: !c.review && rec.kind === 'home' && !!rec.review };
  }
  function listFind(b, rec) {
    var c = listCols(b), p = parts(rec.date), key = p.m * 100 + p.d, via = rec.kind === 'theater' ? rec.theater : rec.via;
    for (var r = listLast(b, c); r > 1; r--) if (md(b.get(r, c.date)) === key && titleKey(b.get(r, c.title)) === titleKey(rec.title) && sq(b.get(r, c.via)) === sq(via)) return r;
    return 0;
  }
  function listDel(b, rec) {
    var r = listFind(b, rec);
    if (!r) throw new Error(parts(rec.date).y + ' 감상 리스트에서 「' + rec.title + '」을(를) 찾지 못했습니다. 엑셀에서 직접 고치신 기록이면 엑셀에서 수정해 주세요.');
    b.deleteRow(r);
  }
  /* 새해 리스트: 작년 파일에서 제목 줄과 모양만 남김 */
  function listNewYear(b) {
    var c = listCols(b), last = listLast(b, c), st = {}, k;
    for (k in c) if (c[k]) st[k] = b.usualStyle(last, c[k]);
    if (!c.review) throw new Error('새해 리스트를 만들 본보기 파일에 단평 칸이 없습니다');
    b.tplStyle = st; b.tplAttrs = (b.row(last) || {}).attrs || '';
    var heads = b.row(1).cells.filter(function (x) { return x.t === 's'; }).map(function (x) { return [x.col, b.sst[+x.v]]; });
    b.rows = b.rows.filter(function (x) { return x.r === 1; }); b.sst = [];
    heads.forEach(function (h) { var x = b.cell(1, h[0]); b.sst.push(h[1]); x.v = String(b.sst.length - 1); });
    b.pre = b.pre.replace(/(<pane\b[^>]*topLeftCell=")[^"]*"/, '$1A2"').replace(/(<selection\b[^>]*activeCell=")[^"]*(" sqref=")[^"]*"/, '$1A2$2A2"');
    return b;
  }

  /* ── 영화영화영화 (통계) ── */
  function need(b, t) { var p = b.find(t); if (!p) throw new Error('영화영화영화에서 「' + t + '」 표를 찾지 못했습니다'); return p; }
  function down(b, r, c, test) { for (var i = r, e = b.lastRow(); i <= e; i++) if (test(b.get(i, c))) return i; return 0; }
  function yearTables(b) {
    return ['요일별 영화 관람 현황', '월별 영화 관람 현황', '영화 종류별 관람 현황 1'].map(function (t) {
      var p = need(b, t), sum = down(b, p.r + 1, p.c, function (v) { return v === '계'; }), first = down(b, p.r + 1, p.c, function (v) { return /^\d{4}/.test(String(v)); });
      if (!sum || !first) throw new Error('「' + t + '」 표의 연도 줄을 찾지 못했습니다');
      return { r: p.r, c: p.c, head: first - 1, first: first, sum: sum };
    });
  }
  function yearOf(v) { var m = String(v).match(/^(\d{4})/); return m ? +m[1] : 0; }
  function ensureYear(b, y) {
    var added = [], t = yearTables(b), last = yearOf(b.get(t[0].sum - 1, t[0].c));
    if (y < yearOf(b.get(t[0].first, t[0].c))) throw new Error('영화영화영화에 ' + y + '년 줄이 없습니다');
    for (var n = last + 1; n <= y; n++) {
      for (var i = 0; i < 3; i++) {
        t = yearTables(b)[i];
        var at = t.sum, age = i === 1 ? b.get(at - 1, t.c + 1) : null;
        b.insertRow(at);
        b.row(at).cells.forEach(function (c) { if (c.f === null && c.s !== null && c.col > t.c) c.zero = true; });
        var hi = i === 0 ? 7 : i === 1 ? 13 : 8;
        for (var c = t.c + 1; c <= t.c + hi; c++) { var x = b.cell(at, c); if (x && x.f !== null) continue; if (i === 2 && (c === t.c + 4)) continue; b.set(at, c, 0); }
        b.set(at, t.c, i === 1 ? String(n) : n);
        if (i === 1) b.set(at, t.c + 1, age + 1);
        if (i === 2) b.set(at, t.c + 5, n);
      }
      added.push(n);
    }
    return added;
  }
  function bump(b, r, c, by, what, out) {
    var v = Number(b.get(r, c)) || 0;
    if (v + by < 0) throw new Error('영화영화영화의 「' + what + '」 숫자가 0보다 작아집니다. 엑셀을 확인해 주세요.');
    b.set(r, c, v + by); out.push({ what: what, from: v, to: v + by });
  }
  function headCol(b, r, from, name, to) { for (var c = from; c <= to; c++) if (sq(b.get(r, c)) === sq(name)) return c; throw new Error('영화영화영화에서 「' + name + '」 칸을 찾지 못했습니다'); }
  function countTable(b, title) {
    var p = need(b, title), head = down(b, p.r + 1, p.c, function (v) { return v !== null; }), r = head + 1;
    while (b.get(r, p.c) !== null && b.get(r, p.c) !== '계') r++;
    return { c: p.c, first: head + 1, last: r - 1 };
  }
  function names(b, title) { var t = countTable(b, title), o = []; for (var r = t.first; r <= t.last; r++) o.push({ name: String(b.get(r, t.c)).trim(), n: Number(b.get(r, t.c + 1)) || 0 }); return o; }
  function bumpName(b, title, name, by, out) {
    var t = countTable(b, title), r, hit = 0;
    for (r = t.first; r <= t.last; r++) if (sq(b.get(r, t.c)) === sq(name)) { hit = r; break; }
    if (!hit) {
      if (by < 0) throw new Error('영화영화영화의 표에서 「' + name + '」을(를) 찾지 못했습니다');
      b.insertRow(t.last + 1, t.last); t.last++; hit = t.last;
      b.set(hit, t.c, name); b.set(hit, t.c + 1, 1); out.push({ what: name, from: 0, to: 1, isNew: true });
    } else {
      bump(b, hit, t.c + 1, by, String(b.get(hit, t.c)).trim(), out);
      if (b.get(hit, t.c + 1) === 0) { b.deleteRow(hit); t.last--; }
    }
    var rows = [], abs = function (x) { return '$' + colName(t.c + 1) + '$' + x; };
    for (r = t.first; r <= t.last; r++) { rows.push([b.get(r, t.c), Number(b.get(r, t.c + 1)) || 0, r]); }
    rows.sort(function (x, y) { return y[1] - x[1] || x[2] - y[2]; });   // 많은 순서로 다시 줄 세우기
    rows.forEach(function (x, i) { var q = t.first + i; if (x[2] !== q) { b.set(q, t.c, x[0]); b.set(q, t.c + 1, x[1]); } });
    for (r = t.first; r <= t.last; r++) { var f = b.cell(r, t.c + 2); if (f && f.f !== null) f.f = 'RANK(' + colName(t.c + 1) + r + ',' + abs(t.first) + ':' + abs(t.last) + ')'; }
  }
  var T_WHO = '영화 같이 본 사람 현황', T_TH = '관람한 영화관 현황';
  function statApply(b, rec, by) {
    var out = [], p = parts(rec.date), years = by > 0 ? ensureYear(b, p.y) : [], t = yearTables(b);
    var row = function (x) { return down(b, x.first, x.c, function (v) { return yearOf(v) === p.y; }); };
    var w = DOW[dowIdx(rec.date)];
    bump(b, row(t[0]), headCol(b, t[0].head, t[0].c + 1, w, t[0].c + 7), by, p.y + '년 ' + w + '요일', out);
    bump(b, row(t[1]), headCol(b, t[1].head, t[1].c + 1, p.m + '월', t[1].c + 14), by, p.y + '년 ' + p.m + '월', out);
    bump(b, row(t[2]), headCol(b, t[2].head, t[2].c + 1, rec.k1, t[2].c + 3), by, p.y + '년 ' + rec.k1, out);
    var k2 = rec.k1 === '단편묶음' ? '단편묶음' : rec.k2;
    bump(b, row(t[2]), headCol(b, t[2].head, t[2].c + 6, k2, t[2].c + 8), by, p.y + '년 ' + k2, out);
    (rec.who.length ? rec.who : ['혼자']).forEach(function (n) { bumpName(b, T_WHO, n, by, out); });
    bumpName(b, T_TH, rec.branch, by, out);
    return { changes: out, years: years };
  }
  function statTotal(b) { var t = yearTables(b)[0]; return b.get(t.sum, t.c + 8); }

  /* ── 극장 이름 ── */
  function splitHall(s) {
    s = String(s).trim().replace(/\s+/g, ' ');
    var m = s.match(/^(.+?)\s+(\S*(?:관|클래스|STARIUM|IMAX))$/i);
    if (m && !/(박물관|미술관|영화관|회관|도서관)$/.test(m[2])) return { branch: m[1].trim(), hall: m[2] };
    m = s.match(/^(.*CGV)\s*(\S.*)$/i);
    return m ? { branch: m[1].trim(), hall: m[2] } : { branch: s, hall: '' };
  }
  function matchBranch(theater, list) {
    var k = sq(theater), best = null, tk = splitHall(theater).branch.split(/\s+/).map(sq).sort().join('');
    list.forEach(function (n) { var q = sq(n); if (k.indexOf(q) === 0 && (!best || q.length > sq(best).length)) best = n; });
    if (!best) list.forEach(function (n) { if (!best && n.split(/\s+/).map(sq).sort().join('') === tk) best = n; });
    return best;
  }

  /* 옛 일지의 다른 표기까지 극장 표 이름으로 맞춤 */
  var OLD = [[/삼성동.*메가박스|코엑스/, '코엑스 메가박스'], [/키넥스/, '부평 키넥스파이브'], [/부평역사/, '롯데시네마 부평역사점'], [/수원역/, '롯데시네마 수원역'], [/신중동|롯데시네마부천|부천롯데/, '롯데시네마 부천 (신중동)'], [/영등포롯데/, '롯데시네마 영등포'], [/스타필드/, '부천스타필드시티 메가박스'], [/아트나인/, '사당 아트나인'], [/쉐프/, '압구정 씨네 드 쉐프'], [/허리우드|^인사동$/, '인사동 허리우드'], [/만화박물관/, '한국만화박물관'], [/씨네코어/, '종로3가 씨네코어'], [/용산/, '용산 CGV'], [/^대학로$|동숭/, '대학로 동숭아트센터'], [/^부천시청$/, '부천시청 어울마당']];
  function branchOf(theater, list) {
    var t = String(theater || '').replace(/GCV|CVG/g, 'CGV'), b = matchBranch(t, list), k = sq(t); if (b || !k) return b;
    for (var i = 0; i < OLD.length; i++) if (OLD[i][0].test(k) && list.indexOf(OLD[i][1]) >= 0) return OLD[i][1];
    var best = null; list.forEach(function (n) { var q = sq(n); if (!best && (q.indexOf(k) >= 0 || k.indexOf(q) >= 0)) best = n; });
    return best;
  }
  function whoOf(s, list) {
    var by = {}; list.forEach(function (n) { by[sq(n)] = n; });
    return String(s || '혼자').split(/[,\/]/).map(function (x) { return x.trim(); }).filter(Boolean).map(function (x) {
      var k = sq(x); if (by[k]) return by[k];
      var c = Object.keys(by).filter(function (q) { return /^[A-Z]+$/.test(q) && k.slice(-q.length) === q || q.length > 6 && q.slice(0, 6) === k.slice(0, 6); })[0];
      return c ? by[c] : x;
    });
  }
  /* 영화영화영화의 표를 화면용으로 읽기 */
  function readStat(b) {
    var t = yearTables(b), o = { y: {}, who: null, th: null, total: 0 }, i, c;
    var cols = function (x, a, w) { return a.map(function (n) { return headCol(b, x.head, x.c + 1, n, x.c + w); }); };
    var cd = cols(t[0], DOW.split(''), 7), cm = cols(t[1], [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12].map(function (n) { return n + '월'; }), 14), k1 = cols(t[2], ['외국영화', '한국영화', '단편묶음'], 3);
    var k2 = ['일반', '애니', '단편묶음'].map(function (n) { return headCol(b, t[2].head, t[2].c + 6, n, t[2].c + 8); });
    var num = function (r, a) { return a.map(function (q) { return Number(b.get(r, q)) || 0; }); };
    for (i = 0; i < t[0].sum - t[0].first; i++) {
      var y = yearOf(b.get(t[0].first + i, t[0].c)), m = String(b.get(t[1].first + i, t[1].c)); if (!y) continue;
      o.y[y] = { d: num(t[0].first + i, cd), m: num(t[1].first + i, cm), k1: num(t[2].first + i, k1), k2: num(t[2].first + i, k2), age: Number(b.get(t[1].first + i, t[1].c + 1)) || null, memo: (m.match(/^\d{4}\s*(.*)$/) || [])[1] || '' };
    }
    o.who = names(b, T_WHO).map(function (x) { return [x.name, x.n]; }); o.th = names(b, T_TH).map(function (x) { return [x.name, x.n]; }); o.total = statTotal(b);
    return o;
  }

  root.MV = { branchOf: branchOf, whoOf: whoOf, readStat: readStat, Book: Book, sq: sq, titleKey: titleKey, parseTime: parseTime, dowIdx: dowIdx, DOW: DOW, parts: parts, logDate: logDate, listDate: listDate, parseLogDate: parseLogDate,
    logCols: logCols, logLast: logLast, logAdd: logAdd, logDel: logDel, logFind: logFind, listCols: listCols, listLast: listLast, listAdd: listAdd, listDel: listDel, listFind: listFind, listNewYear: listNewYear,
    statApply: statApply, statTotal: statTotal, names: names, T_WHO: T_WHO, T_TH: T_TH, splitHall: splitHall, matchBranch: matchBranch, md: md };
})(typeof window !== 'undefined' ? window : globalThis);
if (typeof module !== 'undefined') module.exports = globalThis.MV;
