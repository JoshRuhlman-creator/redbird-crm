// Writes a plain one-tab .xlsx (every cell is text) with no outside packages.
'use strict';
const zlib = require('zlib');
const T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = T[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
const x = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const col = i => { let s = ''; for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
function zip(files) {
  const parts = [], dir = []; let at = 0;
  files.forEach(([name, text]) => {
    const n = Buffer.from(name), raw = Buffer.from(text, 'utf8'), z = zlib.deflateRawSync(raw), h = Buffer.alloc(30), d = Buffer.alloc(46), c = crc(raw);
    h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(8, 8); h.writeUInt16LE(0x21, 12); h.writeUInt32LE(c, 14); h.writeUInt32LE(z.length, 18); h.writeUInt32LE(raw.length, 22); h.writeUInt16LE(n.length, 26);
    d.writeUInt32LE(0x02014b50, 0); d.writeUInt16LE(20, 4); d.writeUInt16LE(20, 6); d.writeUInt16LE(8, 10); d.writeUInt16LE(0x21, 14); d.writeUInt32LE(c, 16); d.writeUInt32LE(z.length, 20); d.writeUInt32LE(raw.length, 24); d.writeUInt16LE(n.length, 28); d.writeUInt32LE(at, 42);
    parts.push(h, n, z); dir.push(d, n); at += 30 + n.length + z.length;
  });
  const cd = Buffer.concat(dir), e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(files.length, 8); e.writeUInt16LE(files.length, 10); e.writeUInt32LE(cd.length, 12); e.writeUInt32LE(at, 16);
  return Buffer.concat([...parts, cd, e]);
}
// rows: arrays of strings, first one is the header. Blank cells are left out.
function workbook(tab, rows) {
  const idx = new Map(), list = []; let used = 0;
  const si = v => { used++; if (!idx.has(v)) { idx.set(v, list.length); list.push(v); } return idx.get(v); };
  const body = rows.map((r, i) => '<row r="' + (i + 1) + '">' + r.map((v, j) => v === '' || v === null || v === undefined ? '' : '<c r="' + col(j) + (i + 1) + '" s="1" t="s"><v>' + si(String(v)) + '</v></c>').join('') + '</row>').join('');
  const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006/', S = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  return zip([
    ['[Content_Types].xml', H + '<Types xmlns="' + P + 'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' + S + 'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + S + 'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="' + S + 'styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="' + S + 'sharedStrings+xml"/></Types>'],
    ['_rels/.rels', H + '<Relationships xmlns="' + P + 'relationships"><Relationship Id="rId1" Type="' + R + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml', H + '<workbook xmlns="' + M + '" xmlns:r="' + R + '"><sheets><sheet name="' + x(tab) + '" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', H + '<Relationships xmlns="' + P + 'relationships"><Relationship Id="rId1" Type="' + R + '/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' + R + '/styles" Target="styles.xml"/><Relationship Id="rId3" Type="' + R + '/sharedStrings" Target="sharedStrings.xml"/></Relationships>'],
    ['xl/styles.xml', H + '<styleSheet xmlns="' + M + '"><fonts count="1"><font><sz val="10"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'],
    ['xl/worksheets/sheet1.xml', H + '<worksheet xmlns="' + M + '"><sheetData>' + body + '</sheetData></worksheet>'],
    ['xl/sharedStrings.xml', H + '<sst xmlns="' + M + '" count="' + used + '" uniqueCount="' + list.length + '">' + list.map(v => '<si><t xml:space="preserve">' + x(v) + '</t></si>').join('') + '</sst>'],
  ]);
}
module.exports = { workbook };
