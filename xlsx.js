// Liest und aendert die Excel-Datei direkt. Nur die betroffenen Zellen werden neu geschrieben.
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = new TextEncoder(), dec = new TextDecoder();

const CRC = new Uint32Array(256).map((_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
function crc32(u) { let c = ~0; for (let i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 255] ^ (c >>> 8); return ~c >>> 0; }
async function pipe(data, stream) { return new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(stream)).arrayBuffer()); }

async function unzip(buf) {
  const u = new Uint8Array(buf), v = new DataView(u.buffer);
  let e = u.length - 22;
  while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('Keine gültige Excel-Datei.');
  const count = v.getUint16(e + 10, true); let p = v.getUint32(e + 16, true);
  const files = [];
  for (let i = 0; i < count; i++) {
    const method = v.getUint16(p + 10, true), time = v.getUint32(p + 12, true), crc = v.getUint32(p + 16, true),
      csize = v.getUint32(p + 20, true), size = v.getUint32(p + 24, true), n = v.getUint16(p + 28, true),
      x = v.getUint16(p + 30, true), c = v.getUint16(p + 32, true), off = v.getUint32(p + 42, true);
    const name = dec.decode(u.subarray(p + 46, p + 46 + n));
    const start = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true);
    files.push({ name, method, time, crc, size, data: u.slice(start, start + csize) });
    p += 46 + n + x + c;
  }
  return files;
}

function zip(files) {
  const parts = [], central = []; let off = 0;
  const head = (len) => { const b = new Uint8Array(len); return [b, new DataView(b.buffer)]; };
  for (const f of files) {
    const name = enc.encode(f.name);
    const [l, lv] = head(30);
    lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, 0x800, true); lv.setUint16(8, f.method, true);
    lv.setUint32(10, f.time, true); lv.setUint32(14, f.crc, true); lv.setUint32(18, f.data.length, true); lv.setUint32(22, f.size, true); lv.setUint16(26, name.length, true);
    const [c, cv] = head(46);
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); c.set(l.subarray(4, 30), 6); cv.setUint32(42, off, true);
    parts.push(l, name, f.data); central.push(c, name); off += 30 + name.length + f.data.length;
  }
  const csize = central.reduce((s, a) => s + a.length, 0);
  const [e, ev] = head(22);
  ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, files.length, true); ev.setUint16(10, files.length, true);
  ev.setUint32(12, csize, true); ev.setUint32(16, off, true);
  return new Blob([...parts, ...central, e], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const colNum = (ref) => [...ref.match(/^[A-Z]+/)[0]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const kids = (el, name) => [...el.children].filter((c) => c.localName === name);

class Workbook {
  static async load(buf) {
    const wb = new Workbook();
    wb.files = await unzip(buf);
    wb.docs = {}; wb.dirty = new Set();
    const ss = await wb.doc('xl/sharedStrings.xml', true);
    wb.strings = ss ? kids(ss.documentElement, 'si').map((si) => [...si.getElementsByTagNameNS(NS, 't')].filter((t) => t.parentNode.localName !== 'rPh').map((t) => t.textContent).join('')) : [];
    const rels = await wb.doc('xl/_rels/workbook.xml.rels');
    const target = {};
    for (const r of rels.documentElement.children) target[r.getAttribute('Id')] = r.getAttribute('Target').replace(/^\/?(xl\/)?/, 'xl/');
    wb.sheets = {};
    for (const s of (await wb.doc('xl/workbook.xml')).getElementsByTagNameNS(NS, 'sheet')) {
      wb.sheets[s.getAttribute('name')] = target[s.getAttributeNS(RNS, 'id')];
    }
    for (const n of ['Übersicht', 'Rechnungen', 'Kunden', 'Objekte']) {
      if (!wb.sheets[n]) throw new Error(`Blatt „${n}“ fehlt in der Datei.`);
      await wb.doc(wb.sheets[n]);
    }
    return wb;
  }
  async doc(path, optional) {
    if (this.docs[path]) return this.docs[path];
    const f = this.files.find((x) => x.name === path);
    if (!f) { if (optional) return null; throw new Error('Datei unvollständig: ' + path); }
    const raw = f.method === 8 ? await pipe(f.data, new DecompressionStream('deflate-raw')) : f.data;
    return (this.docs[path] = new DOMParser().parseFromString(dec.decode(raw), 'application/xml'));
  }
  sheet(name) { return this.docs[this.sheets[name]]; }
  rowEl(name, r) {
    const data = this.sheet(name).getElementsByTagNameNS(NS, 'sheetData')[0];
    let after = null;
    for (const row of data.children) {
      const n = +row.getAttribute('r');
      if (n === r) return row;
      if (n > r) { after = row; break; }
    }
    const row = this.sheet(name).createElementNS(NS, 'row');
    row.setAttribute('r', r); data.insertBefore(row, after);
    return row;
  }
  cell(name, ref) {
    const data = this.sheet(name).getElementsByTagNameNS(NS, 'sheetData')[0];
    const r = ref.match(/\d+$/)[0];
    for (const row of data.children) if (row.getAttribute('r') === r) return kids(row, 'c').find((c) => c.getAttribute('r') === ref) || null;
    return null;
  }
  get(name, ref) {
    const c = this.cell(name, ref);
    if (!c) return '';
    const t = c.getAttribute('t');
    if (t === 'inlineStr') return [...c.getElementsByTagNameNS(NS, 't')].map((x) => x.textContent).join('');
    const v = kids(c, 'v')[0];
    if (!v || t === 'e') return '';
    if (t === 's') return this.strings[+v.textContent];
    if (t === 'str') return v.textContent;
    return v.textContent === '' ? '' : Number(v.textContent);
  }
  // Format einer leeren Zelle: von der Zeile, sonst von der Spalte (Excel legt leere Zellen oft nicht an)
  inherit(name, c, ref) {
    if (c.hasAttribute('s')) return c;
    const row = c.parentNode, n = colNum(ref);
    const col = [...this.sheet(name).getElementsByTagNameNS(NS, 'col')].find((x) => +x.getAttribute('min') <= n && n <= +x.getAttribute('max'));
    const style = row.getAttribute('customFormat') === '1' ? row.getAttribute('s') : col && col.getAttribute('style');
    if (style) c.setAttribute('s', style);
    return c;
  }
  ensure(name, ref) {
    let c = this.cell(name, ref);
    if (c) return this.inherit(name, c, ref);
    const row = this.rowEl(name, +ref.match(/\d+$/)[0]);
    row.removeAttribute('spans');
    c = this.sheet(name).createElementNS(NS, 'c'); c.setAttribute('r', ref);
    row.insertBefore(c, kids(row, 'c').find((x) => colNum(x.getAttribute('r')) > colNum(ref)) || null);
    return this.inherit(name, c, ref);
  }
  // Wert schreiben (Zahl, Text oder null = leeren). Format der Zelle bleibt.
  set(name, ref, value) {
    const c = this.ensure(name, ref), doc = this.sheet(name);
    c.removeAttribute('t'); while (c.firstChild) c.firstChild.remove();
    if (typeof value === 'number') {
      const v = doc.createElementNS(NS, 'v'); v.textContent = String(value); c.appendChild(v);
    } else if (value) {
      c.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(NS, 'is'), t = doc.createElementNS(NS, 't');
      t.textContent = value; is.appendChild(t); c.appendChild(is);
    }
    this.dirty.add(this.sheets[name]);
  }
  // Formel anlegen (falls Zeile noch keine hat) und das Ergebnis fuer die Vorschau mitschreiben.
  formula(name, ref, formula, result) {
    const c = this.ensure(name, ref), doc = this.sheet(name);
    let f = kids(c, 'f')[0];
    if (!f) { f = doc.createElementNS(NS, 'f'); f.textContent = formula; c.appendChild(f); }
    kids(c, 'v').forEach((v) => v.remove()); c.removeAttribute('t');
    if (result !== undefined && result !== '') {
      if (typeof result === 'string') c.setAttribute('t', 'str');
      const v = doc.createElementNS(NS, 'v'); v.textContent = String(result); c.appendChild(v);
    }
    this.dirty.add(this.sheets[name]);
  }
  async save() {
    const main = await this.doc('xl/workbook.xml');
    let calc = main.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!calc) { calc = main.createElementNS(NS, 'calcPr'); main.documentElement.appendChild(calc); }
    calc.setAttribute('fullCalcOnLoad', '1'); // Excel rechnet beim Oeffnen alles neu
    this.dirty.add('xl/workbook.xml');
    // Die Rechenkette passt nach Aenderungen nicht mehr (Excel meldet sonst "repariert"); Excel baut sie neu auf
    for (const [path, tag, attr] of [['xl/_rels/workbook.xml.rels', 'Relationship', 'Target'], ['[Content_Types].xml', 'Override', 'PartName']]) {
      const x = await this.doc(path);
      for (const el of [...x.getElementsByTagName(tag)]) if (el.getAttribute(attr).endsWith('calcChain.xml')) { el.remove(); this.dirty.add(path); }
    }
    const out = [];
    for (const f of this.files) {
      if (f.name === 'xl/calcChain.xml') continue;
      if (!this.dirty.has(f.name)) { out.push(f); continue; }
      let xml = new XMLSerializer().serializeToString(this.docs[f.name]);
      if (!xml.startsWith('<?xml')) xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xml;
      const raw = enc.encode(xml);
      out.push({ ...f, method: 8, crc: crc32(raw), size: raw.length, data: await pipe(raw, new CompressionStream('deflate-raw')) });
    }
    return zip(out);
  }
}
