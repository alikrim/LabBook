// قراءة وكتابة ملفات Excel (xlsx) وقراءة Word (docx) بدون مكتبات: كلها ملفات مضغوطة فيها XML

/* ---------- قراءة ZIP ---------- */
async function inflate(bytes) {
  const ds = new DecompressionStream('deflate-raw');
  const out = new Blob([bytes]).stream().pipeThrough(ds);
  return new Uint8Array(await new Response(out).arrayBuffer());
}

export async function unzip(buf, wanted) {
  const b = new Uint8Array(buf), dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let eocd = -1;
  for (let i = b.length - 22; i >= Math.max(0, b.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('ليس ملفاً مضغوطاً');
  const n = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const files = {}, dec = new TextDecoder();
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    const name = dec.decode(b.subarray(p + 46, p + 46 + nl));
    p += 46 + nl + el + cl;
    if (!wanted(name)) continue;
    const ln = dv.getUint16(off + 26, true), le = dv.getUint16(off + 28, true);
    const data = b.subarray(off + 30 + ln + le, off + 30 + ln + le + csize);
    files[name] = dec.decode(method === 0 ? data : await inflate(data));
  }
  return files;
}

/* ---------- كتابة ZIP (بدون ضغط) ---------- */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(d) { let c = 0xFFFFFFFF; for (let i = 0; i < d.length; i++) c = CRC[(c ^ d[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

export function zip(entries) {
  const enc = new TextEncoder(), parts = [], central = [];
  let off = 0;
  for (const [name, text] of entries) {
    const nb = enc.encode(name), data = enc.encode(text), crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
    h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true);
    h.setUint16(26, nb.length, true);
    parts.push(new Uint8Array(h.buffer), nb, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
    c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
    c.setUint16(28, nb.length, true); c.setUint32(42, off, true);
    central.push(new Uint8Array(c.buffer), nb);
    off += 30 + nb.length + data.length;
  }
  const csize = central.reduce((a, x) => a + x.length, 0);
  const e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, entries.length, true); e.setUint16(10, entries.length, true);
  e.setUint32(12, csize, true); e.setUint32(16, off, true);
  const all = [...parts, ...central, new Uint8Array(e.buffer)];
  const out = new Uint8Array(all.reduce((a, x) => a + x.length, 0));
  let p = 0; for (const x of all) { out.set(x, p); p += x.length; }
  return out;
}

/* ---------- قراءة الجداول ---------- */
const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const tags = (el, name) => Array.from(el.getElementsByTagName(name));

function colIndex(ref) { let n = 0; for (const ch of ref) { if (/[A-Za-z]/.test(ch)) n = n * 26 + (ch.toUpperCase().charCodeAt(0) - 64); else break; } return n - 1; }

export async function readTable(buf) {
  const files = await unzip(buf, n => n === 'xl/sharedStrings.xml' || n.startsWith('xl/worksheets/sheet') || n === 'word/document.xml');
  if (files['word/document.xml']) return readDocx(files['word/document.xml']);
  const sheet = Object.keys(files).filter(k => k.startsWith('xl/worksheets/sheet') && k.endsWith('.xml')).sort()[0];
  if (!sheet) throw new Error('ليس ملف Excel أو Word');
  const strings = files['xl/sharedStrings.xml'] ? tags(xml(files['xl/sharedStrings.xml']), 'si').map(si => tags(si, 't').map(t => t.textContent).join('')) : [];
  const rows = [];
  for (const r of tags(xml(files[sheet]), 'row')) {
    const row = {};
    for (const c of tags(r, 'c')) {
      const t = c.getAttribute('t') || '';
      const v = tags(c, 'v')[0]?.textContent ?? tags(c, 't').map(x => x.textContent).join('');
      row[colIndex(c.getAttribute('r') || 'A1')] = (t === 's' ? strings[parseInt(v)] ?? '' : v).trim();
    }
    const ks = Object.keys(row).map(Number);
    if (ks.length) { const m = Math.max(...ks); rows.push(Array.from({ length: m + 1 }, (_, i) => row[i] ?? '')); }
  }
  return rows;
}

function readDocx(s) {
  const d = xml(s), rows = [];
  const inTable = el => { for (let p = el.parentNode; p; p = p.parentNode) if (p.nodeName === 'w:tbl') return p; return null; };
  for (const tbl of tags(d, 'w:tbl')) {
    if (inTable(tbl)) continue;
    for (const tr of Array.from(tbl.childNodes).filter(n => n.nodeName === 'w:tr'))
      rows.push(Array.from(tr.childNodes).filter(n => n.nodeName === 'w:tc').map(tc => tags(tc, 'w:t').map(t => t.textContent).join('').trim()));
  }
  if (rows.length) return rows;
  return tags(d, 'w:p').map(p => tags(p, 'w:t').map(t => t.textContent).join('').trim()).filter(Boolean).map(x => [x]);
}

export function guessNameColumn(rows) {
  const cols = Math.max(0, ...rows.map(r => r.length));
  for (const r of rows.slice(0, 5)) for (let i = 0; i < r.length; i++) if (r[i].includes('اسم') || r[i].includes('الأسم')) return i;
  let best = 0, bs = -1;
  for (let c = 0; c < cols; c++) {
    const sc = rows.reduce((a, r) => a + (/\p{L}/u.test(r[c] || '') ? (r[c] || '').length : 0), 0);
    if (sc > bs) { bs = sc; best = c; }
  }
  return best;
}

const headerWords = new Set(['ت', 'الاسم', 'اسم الطالب', 'الأسم', 'اسم الطالب الرباعي', 'الاسم الرباعي', 'اسم']);
export function cleanNames(lines) {
  const seen = new Set();
  for (const raw of lines) {
    let s = String(raw).replace(/ /g, ' ').trim();
    s = s.replace(/^[\s\d٠-٩.\-–_)(:/\\|*•]+/, '').replace(/\s+/g, ' ').trim();
    if (!s || headerWords.has(s) || !/\p{L}/u.test(s)) continue;
    seen.add(s);
  }
  return [...seen];
}

/* ---------- كتابة xlsx ---------- */
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function col(i) { let n = i + 1, s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="3"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font><font><b/><sz val="14"/><name val="Arial"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E2F3"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="5">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf>
</cellXfs></styleSheet>`;

function sheetXml(lines, sh, teacher) {
  const ncol = Math.max(...sh.table.map(r => r.length));
  const last = col(ncol - 1);
  let s = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews><cols>`;
  for (let c = 0; c < ncol; c++) {
    const w = c === 0 ? 5 : c === 1 ? 32 : Math.max(7, String(sh.table[0][c] ?? '    ').length * 1.1);
    s += `<col min="${c + 1}" max="${c + 1}" width="${w}" customWidth="1"/>`;
  }
  s += '</cols><sheetData>';
  let r = 1; const merges = [];
  const text = (ref, v, st) => `<c r="${ref}" t="inlineStr" s="${st}"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  lines.forEach((line, i) => { s += `<row r="${r}">${text('A' + r, line, i === 0 ? 3 : 4)}</row>`; merges.push(`A${r}:${last}${r}`); r++; });
  r++;
  sh.table.forEach((row, ri) => {
    s += `<row r="${r}">`;
    for (let c = 0; c < ncol; c++) {
      const ref = col(c) + r, st = ri === 0 ? 1 : 2, v = row[c];
      if (typeof v === 'number') s += `<c r="${ref}" s="${st}"><v>${v}</v></c>`;
      else if (v == null || v === '') s += `<c r="${ref}" s="${st}"/>`;
      else s += text(ref, v, st);
    }
    s += '</row>'; r++;
  });
  r += 2;
  s += `<row r="${r}">${text('B' + r, 'مدرس المادة: ' + (teacher || ''), 4)}${text(col(Math.max(2, ncol - 2)) + r, 'رئيس القسم:', 4)}</row>`;
  s += `</sheetData><mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>`;
  s += `<pageSetup orientation="${ncol > 9 ? 'landscape' : 'portrait'}" fitToWidth="1" fitToHeight="0"/></worksheet>`;
  return s;
}

/** headFor(sheet): أسطر الرأس فوق الجدول؛ sheets: [{name, title, table}] */
export function buildXlsx(headFor, sheets, teacher) {
  const used = new Set();
  const names = sheets.map(sh => {
    let n = sh.name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 28) || 'ورقة', base = n, k = 2;
    while (used.has(n)) n = `${base} ${k++}`; used.add(n); return n;
  });
  const NS = 'http://schemas.openxmlformats.org';
  const e = [
    ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${NS}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') + '</Types>'],
    ['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS}/package/2006/relationships"><Relationship Id="rId1" Type="${NS}/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${NS}/spreadsheetml/2006/main" xmlns:r="${NS}/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>` +
      names.map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') + '</sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS}/package/2006/relationships">` +
      sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${NS}/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
      `<Relationship Id="rId${sheets.length + 1}" Type="${NS}/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', STYLES],
    ...sheets.map((sh, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheetXml(headFor(sh), sh, teacher)])
  ];
  return zip(e);
}
