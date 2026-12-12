/* Minimální čtečka .xlsx bez externích knihoven (jen čtení hodnot buněk).
   .xlsx = ZIP s XML soubory; rozbalení přes DecompressionStream (iOS 16.4+).
   Vrací [{ name, rows: [[...hodnoty...]] }] v pořadí listů v sešitu. */
'use strict';

const XLSX_MIN = (function () {
  const u16 = (b, o) => b[o] | (b[o + 1] << 8);
  const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;

  // --- ZIP: centrální adresář ---
  function zipEntries(buf) {
    const b = new Uint8Array(buf);
    let eocd = -1;
    for (let i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) {
      if (u32(b, i) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('Soubor není platný .xlsx (ZIP).');
    const count = u16(b, eocd + 10);
    let p = u32(b, eocd + 16);
    const out = new Map();
    for (let n = 0; n < count; n++) {
      if (u32(b, p) !== 0x02014b50) throw new Error('Poškozený .xlsx (ZIP adresář).');
      const method = u16(b, p + 10), csize = u32(b, p + 20);
      const nl = u16(b, p + 28), xl = u16(b, p + 30), cl = u16(b, p + 32), lho = u32(b, p + 42);
      const name = new TextDecoder().decode(b.subarray(p + 46, p + 46 + nl));
      const start = lho + 30 + u16(b, lho + 26) + u16(b, lho + 28);
      out.set(name, { method, data: b.subarray(start, start + csize) });
      p += 46 + nl + xl + cl;
    }
    return out;
  }
  async function inflate({ method, data }) {
    if (method === 0) return data;
    if (method !== 8) throw new Error('Nepodporovaná komprese v .xlsx: ' + method);
    if (typeof DecompressionStream === 'undefined') throw new Error('Prohlížeč neumí rozbalit .xlsx (potřeba iOS 16.4 nebo novější).');
    const s = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  async function readText(zip, name) {
    const e = zip.get(name);
    return e ? new TextDecoder('utf-8').decode(await inflate(e)) : null;
  }

  // --- XML pomocníci ---
  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const unxml = s => s
    .replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) =>
      e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1)) : (ENT[e] ?? m))
    .replace(/_x([0-9A-F]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
  const attr = (s, name) => { const m = new RegExp('\\b' + name + '="([^"]*)"').exec(s); return m ? unxml(m[1]) : null; };
  const texts = xml => {
    xml = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
    let s = ''; const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g; let m;
    while ((m = re.exec(xml))) s += unxml(m[1]);
    return s;
  };
  const colIndex = ref => { let n = 0; for (const ch of ref.replace(/\d+$/, '')) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
  const resolve = (base, target) => {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
    return parts.join('/');
  };

  function parseSheet(xml, shared) {
    const sd = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml);
    if (!sd) return [];
    const rows = [];
    const reRow = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
    const reCell = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let m, rowNo = 0;
    while ((m = reRow.exec(sd[1]))) {
      const r = attr(m[1], 'r'); rowNo = r ? +r : rowNo + 1;
      const row = []; let col = -1, c;
      reCell.lastIndex = 0;
      const body = m[2] || '';
      while ((c = reCell.exec(body))) {
        const ref = attr(c[1], 'r'); col = ref ? colIndex(ref) : col + 1;
        const t = attr(c[1], 't'), inner = c[2] || '';
        const v = /<v>([\s\S]*?)<\/v>/.exec(inner);
        let val = '';
        if (t === 's') val = v ? (shared[+v[1]] ?? '') : '';
        else if (t === 'inlineStr') val = texts(inner);
        else if (t === 'b') val = v ? (v[1] === '1' ? 'ANO' : 'NE') : '';
        else if (t === 'e') val = '';
        else val = v ? unxml(v[1]) : '';
        row[col] = val;
      }
      for (let i = 0; i < row.length; i++) if (row[i] === undefined) row[i] = '';
      rows[rowNo - 1] = row;
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }

  async function read(buf) {
    const zip = zipEntries(buf);
    const wb = await readText(zip, 'xl/workbook.xml');
    if (!wb) throw new Error('V souboru chybí sešit (není to .xlsx?).');
    const rels = (await readText(zip, 'xl/_rels/workbook.xml.rels')) || '';
    const relMap = {};
    for (const m of rels.matchAll(/<Relationship\b([^>]*)\/?>/g)) relMap[attr(m[1], 'Id')] = attr(m[1], 'Target');
    const sst = await readText(zip, 'xl/sharedStrings.xml');
    const shared = sst ? [...sst.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => m[1] ? texts(m[1]) : '') : [];
    const sheets = [];
    for (const m of wb.matchAll(/<sheet\b([^>]*)\/?>/g)) {
      const name = attr(m[1], 'name'), rid = attr(m[1], 'r:id');
      const target = relMap[rid]; if (!target) continue;
      const xml = await readText(zip, resolve('xl/workbook.xml', target));
      if (xml) sheets.push({ name, hidden: !!attr(m[1], 'state') && attr(m[1], 'state') !== 'visible', rows: parseSheet(xml, shared) });
    }
    return sheets;
  }
  const isXlsx = buf => { const b = new Uint8Array(buf, 0, 4); return b[0] === 0x50 && b[1] === 0x4b && b[2] === 3 && b[3] === 4; };
  return { read, isXlsx };
})();

if (typeof module !== 'undefined') module.exports = XLSX_MIN;
