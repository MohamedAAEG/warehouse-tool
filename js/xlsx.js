/* أداة الجرد — كتابة وقراءة ملفات Excel (.xlsx) وعمل ملف zip، من غير أي مكتبة خارجية.
 * الكاتب والقارئ منقولين من السيستم نفسه (V26UI.html → XLSX26) علشان الملف يتقري هناك زي ما هو.
 */
(function (root) {
  'use strict';

  var CRC = (function () { var t = [], c; for (var n = 0; n < 256; n++) { c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b, prev) { var c = prev === undefined ? 0xFFFFFFFF : (prev ^ 0xFFFFFFFF) >>> 0; for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function utf8(s) { return new TextEncoder().encode(s); }
  function u16(v) { return [v & 255, (v >>> 8) & 255]; }
  function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
  function dosTime(d) { return ((d.getHours() << 11) | (d.getMinutes() << 5) | (Math.floor(d.getSeconds() / 2))) & 0xFFFF; }
  function dosDate(d) { return (((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate()) & 0xFFFF; }

  /**
   * zip من غير ضغط (store). entries: [{ name, data: Uint8Array | Blob, crc?, size? }]
   * لو data Blob لازم crc و size يكونوا محسوبين (بنحسبهم وقت حفظ الصورة).
   * بيرجّع Blob (مش بيجمّع الصور في الذاكرة).
   */
  function zipBlob(entries, when) {
    var d = when || new Date(), t = dosTime(d), dt = dosDate(d);
    var parts = [], central = [], off = 0;
    entries.forEach(function (f) {
      var nm = utf8(f.name), isBlob = !ArrayBuffer.isView(f.data);
      var sz = isBlob ? f.size : f.data.length, crc = isBlob ? f.crc : crc32(f.data);
      if (typeof sz !== 'number' || typeof crc !== 'number') throw new Error('بيانات ملف ناقصة: ' + f.name);
      var lh = new Uint8Array([].concat([0x50, 0x4b, 3, 4], u16(20), u16(0x0800), u16(0), u16(t), u16(dt), u32(crc), u32(sz), u32(sz), u16(nm.length), u16(0)));
      parts.push(lh, nm, f.data);
      central.push(new Uint8Array([].concat([0x50, 0x4b, 1, 2], u16(20), u16(20), u16(0x0800), u16(0), u16(t), u16(dt), u32(crc), u32(sz), u32(sz), u16(nm.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off))), nm);
      off += lh.length + nm.length + sz;
    });
    if (off > 0xFFFFFFFF - 1e6) throw new Error('حجم الملف أكبر من 4 جيجا. قسّم الجردة');
    var cSize = central.reduce(function (a, p) { return a + p.length; }, 0);
    var end = new Uint8Array([].concat([0x50, 0x4b, 5, 6], u16(0), u16(0), u16(entries.length), u16(entries.length), u32(cSize), u32(off), u16(0)));
    return new Blob(parts.concat(central, [end]), { type: 'application/zip' });
  }
  /** zip صغير في الذاكرة (لملف الإكسل نفسه). */
  function zipBytes(files) {
    var parts = [], central = [], off = 0;
    files.forEach(function (f) {
      var nm = utf8(f.name), crc = crc32(f.data), sz = f.data.length;
      var lh = [].concat([0x50, 0x4b, 3, 4], u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(sz), u32(sz), u16(nm.length), u16(0));
      parts.push(new Uint8Array(lh), nm, f.data);
      central.push(new Uint8Array([].concat([0x50, 0x4b, 1, 2], u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0x21), u32(crc), u32(sz), u32(sz), u16(nm.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off))), nm);
      off += lh.length + nm.length + sz;
    });
    var cSize = central.reduce(function (a, p) { return a + p.length; }, 0);
    var end = new Uint8Array([].concat([0x50, 0x4b, 5, 6], u16(0), u16(0), u16(files.length), u16(files.length), u32(cSize), u32(off), u16(0)));
    var all = parts.concat(central, [end]), total = all.reduce(function (a, p) { return a + p.length; }, 0), out = new Uint8Array(total), pos = 0;
    all.forEach(function (p) { out.set(p, pos); pos += p.length; });
    return out;
  }

  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ''); }
  function colName(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function colIndex(ref) { var m = /^([A-Z]+)/.exec(ref || ''), n = 0; if (!m) return -1; for (var i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64); return n - 1; }

  function sheetXml(rows) {
    var sd = rows.map(function (r, ri) {
      return '<row r="' + (ri + 1) + '">' + r.map(function (v, ci) {
        var ref = colName(ci) + (ri + 1), st = ri === 0 ? ' s="1"' : '';
        if (v === null || v === undefined || v === '') return '';
        if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '"' + st + '><v>' + v + '</v></c>';
        return '<c r="' + ref + '" t="inlineStr"' + st + '><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
      }).join('') + '</row>';
    }).join('');
    var widths = (rows[0] || []).map(function (h, i) { var w = 10; rows.slice(0, 200).forEach(function (r) { w = Math.max(w, String(r[i] == null ? '' : r[i]).length + 2); }); return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + Math.min(w, 50) + '" customWidth="1"/>'; }).join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView rightToLeft="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' + (widths ? '<cols>' + widths + '</cols>' : '') + '<sheetData>' + sd + '</sheetData></worksheet>';
  }

  /**
   * sheets: [{ name, rows: [[...]] }] — الصف الأول في كل ورقة عناوين (عريض).
   * الأرقام بتتكتب أرقام والباقي نص (الباركود نص علشان مايتغيرش).
   * الورقة الأولى هي اللي السيستم بيقراها.
   */
  function writeXlsx(sheets) {
    if (!Array.isArray(sheets) || !sheets.length) throw new Error('مفيش بيانات للملف');
    var names = sheets.map(function (s, i) { return esc(String(s.name || ('Sheet' + (i + 1))).replace(/[\\\/\?\*\[\]:]/g, ' ').slice(0, 31)); });
    var ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('')
      + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>';
    var wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
      + names.map(function (n, i) { return '<sheet name="' + n + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets></workbook>';
    var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('')
      + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7E9EE"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf fontId="1" fillId="2" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    var files = [
      { name: '[Content_Types].xml', data: utf8(ct) },
      { name: '_rels/.rels', data: utf8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>') },
      { name: 'xl/workbook.xml', data: utf8(wb) },
      { name: 'xl/_rels/workbook.xml.rels', data: utf8(rels) },
      { name: 'xl/styles.xml', data: utf8(styles) }
    ];
    sheets.forEach(function (s, i) { files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: utf8(sheetXml(s.rows || [])) }); });
    return zipBytes(files);
  }

  /* ---------- القراءة (نفس قارئ السيستم) ---------- */

  function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') return Promise.reject(new Error('المتصفح ده مايقراش ملفات Excel المضغوطة. احفظ الملف بصيغة CSV وجرّب تاني'));
    return new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer().then(function (ab) { return new Uint8Array(ab); });
  }
  function unzip(buf) {
    var b = new Uint8Array(buf), dv = new DataView(b.buffer, b.byteOffset, b.byteLength), eocd = -1;
    for (var i = b.length - 22; i >= Math.max(0, b.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) return Promise.reject(new Error('الملف ليس ملف Excel سليم (.xlsx)'));
    var n = dv.getUint16(eocd + 10, true), p = dv.getUint32(eocd + 16, true), list = [];
    for (var k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var method = dv.getUint16(p + 10, true), csz = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
      var name = new TextDecoder().decode(b.subarray(p + 46, p + 46 + nl));
      var ds = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      list.push({ name: name, method: method, data: b.subarray(ds, ds + csz) });
      p += 46 + nl + el + cl;
    }
    var want = list.filter(function (f) { return /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/[^\/]+\.xml)$/.test(f.name); });
    return Promise.all(want.map(function (f) {
      if (f.method === 0) return Promise.resolve([f.name, f.data]);
      if (f.method !== 8) return Promise.reject(new Error('طريقة ضغط غير مدعومة في الملف'));
      return inflateRaw(f.data).then(function (u) { return [f.name, u]; });
    })).then(function (pairs) { var o = {}; pairs.forEach(function (x) { o[x[0]] = x[1]; }); return o; });
  }
  function unesc(s) { return String(s).replace(/&#x([0-9a-fA-F]+);/g, function (m, h) { return String.fromCodePoint(parseInt(h, 16)); }).replace(/&#(\d+);/g, function (m, d) { return String.fromCodePoint(+d); }).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
  function texts(xml) { var out = '', re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>|<t(?:\s[^>]*)?\/>/g, m; while ((m = re.exec(xml))) out += m[1] ? unesc(m[1]) : ''; return out; }
  /** ArrayBuffer → Promise<[[...]]> للورقة الأولى. */
  function readXlsx(buf) {
    return unzip(buf).then(function (z) {
      var dec = function (n) { return z[n] ? new TextDecoder().decode(z[n]) : ''; };
      var shared = [], ss = dec('xl/sharedStrings.xml');
      if (ss) { var re = /<si>([\s\S]*?)<\/si>|<si\/>/g, m; while ((m = re.exec(ss))) shared.push(m[1] ? texts(m[1]) : ''); }
      var path = '', wb = dec('xl/workbook.xml'), rels = dec('xl/_rels/workbook.xml.rels');
      var first = /<sheet\b[^>]*\br:id="([^"]+)"/.exec(wb);
      if (first && rels) { var rr = new RegExp('<Relationship\\b[^>]*Id="' + first[1] + '"[^>]*Target="([^"]+)"').exec(rels) || new RegExp('<Relationship\\b[^>]*Target="([^"]+)"[^>]*Id="' + first[1] + '"').exec(rels); if (rr) path = 'xl/' + rr[1].replace(/^\/?xl\//, '').replace(/^\//, ''); }
      if (!z[path]) path = Object.keys(z).filter(function (k) { return /^xl\/worksheets\/[^\/]+\.xml$/.test(k); }).sort()[0];
      if (!path) throw new Error('لم أجد ورقة بيانات في الملف');
      var xml = dec(path), rows = [], rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g, rm, auto = 0;
      while ((rm = rowRe.exec(xml))) {
        var rn = /\br="(\d+)"/.exec(rm[1]), ri = rn ? +rn[1] - 1 : auto; auto = ri + 1;
        var row = [], cRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, cm, ci = 0;
        while ((cm = cRe.exec(rm[2]))) {
          var at = cm[1], body = cm[2] || '', ref = /\br="([A-Z]+\d+)"/.exec(at), t = /\bt="([^"]+)"/.exec(at);
          var idx = ref ? colIndex(ref[1]) : ci; ci = idx + 1;
          var vm = /<v>([\s\S]*?)<\/v>/.exec(body), v = vm ? unesc(vm[1]) : '';
          var type = t ? t[1] : '';
          if (type === 's') v = shared[+v] || '';
          else if (type === 'inlineStr') v = texts(body);
          else if (type === 'b') v = v === '1' ? 'نعم' : 'لا';
          row[idx] = v;
        }
        for (var q = 0; q < row.length; q++) if (row[q] === undefined) row[q] = '';
        rows[ri] = row;
      }
      for (var r = 0; r < rows.length; r++) if (!rows[r]) rows[r] = [];
      return rows;
    });
  }
  function readCsv(text) {
    text = String(text).replace(/^﻿/, '');
    var first = text.split(/\r?\n/)[0] || '', sep = [',', ';', '\t'].sort(function (a, b) { return first.split(b).length - first.split(a).length; })[0];
    var rows = [], row = [], cur = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === sep) { row.push(cur); cur = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
      else cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }
  /** ملف (xlsx أو csv) → Promise<[[...]]> */
  function readFile(file) {
    var nm = String(file.name || '').toLowerCase();
    if (/\.xls$/.test(nm)) return Promise.reject(new Error('صيغة xls القديمة غير مدعومة. احفظ الملف من Excel بصيغة xlsx'));
    return file.arrayBuffer().then(function (ab) {
      var b = new Uint8Array(ab);
      if (b[0] === 0x50 && b[1] === 0x4b) return readXlsx(ab);
      return readCsv(new TextDecoder('utf-8').decode(b));
    });
  }

  var api = { crc32: crc32, zipBlob: zipBlob, zipBytes: zipBytes, writeXlsx: writeXlsx, readXlsx: readXlsx, readCsv: readCsv, readFile: readFile, unzip: unzip };
  root.WTXlsx = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : this);
