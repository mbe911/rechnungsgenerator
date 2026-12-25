// Rechnung als DIN-A4-PDF. Helvetica ist in jedem PDF-Leser eingebaut (Arial hat dieselben Breiten).
const euro = (n) => n.toLocaleString('de-DE', { minimumFractionDigits: 2, maximumFractionDigits: 2, useGrouping: true }) + ' €';
const p2 = (n) => String(n).padStart(2, '0');
const dDate = (d) => `${p2(d.getDate())}.${p2(d.getMonth() + 1)}.${d.getFullYear()}`;
const dTime = (s) => { const d = fromSerial(s); return `${dDate(d)} ${p2(d.getHours())}:${p2(d.getMinutes())}`; };
const ansi = (s) => [...s].map((ch) => {
  const special = { '€': 128, '–': 150, '—': 151, '„': 132, '“': 147, '”': 148, '’': 146, '•': 149 }[ch];
  const c = special || ch.charCodeAt(0);
  const x = c < 256 ? String.fromCharCode(c) : '?';
  return '\\()'.includes(x) ? '\\' + x : x;
}).join('');

function makePdf(inv) {
  const W = 595, H = 842, L = 56, R = 539;
  const ctx = document.createElement('canvas').getContext('2d');
  const width = (s, size, bold) => { ctx.font = `${bold ? 'bold ' : ''}100px Helvetica, Arial`; return ctx.measureText(s).width * size / 100; };
  const pages = []; let out, y;
  const text = (s, x, size = 10, o = {}) => {
    if (!s) return;
    if (o.right) x -= width(s, size, o.bold);
    out.push(`BT /F${o.bold ? 2 : 1} ${size} Tf ${o.grey ? '0.45' : '0'} g ${x.toFixed(2)} ${(H - y).toFixed(2)} Td (${ansi(s)}) Tj ET`);
  };
  const line = (x1, x2, grey = 0.75, w = 0.6) => out.push(`${grey} G ${w} w ${x1} ${(H - y).toFixed(2)} m ${x2} ${(H - y).toFixed(2)} l S`);
  const wrap = (s, size, max, bold) => {
    const rows = ['']; for (const word of s.split(' ')) {
      const t = rows[rows.length - 1] ? rows[rows.length - 1] + ' ' + word : word;
      if (width(t, size, bold) > max && rows[rows.length - 1]) rows.push(word); else rows[rows.length - 1] = t;
    } return rows;
  };
  const para = (s, o) => { for (const r of wrap(s, 10, R - L, o && o.bold)) { text(r, L, 10, o); y += 14; } };
  const newPage = () => { out = []; pages.push(out); y = 62; };
  const cols = { pos: L, obj: L + 62, beg: L + 205, end: L + 290, std: 438, lohn: 486 };
  const tableHead = () => {
    const b = { bold: true };
    text('Position', cols.pos, 9, b); text('Auftrag / Objekt', cols.obj, 9, b); text('Beginn', cols.beg, 9, b); text('Ende', cols.end, 9, b);
    text('Std.', cols.std, 9, { bold: true, right: true }); text('€/Std.', cols.lohn, 9, { bold: true, right: true }); text('Betrag', R, 9, { bold: true, right: true });
    y += 6; line(L, R, 0.2, 0.9); y += 13;
  };
  const room = (need) => { if (y + need > H - 50) { newPage(); return true; } return false; };

  newPage();
  text(inv.name, L, 18, { bold: true }); text(inv.kopf, R, 18, { bold: true, right: true });
  y += 40; text(inv.absender, L, 7.5, { grey: true }); y += 4; line(L, L + 250);
  y += 18;
  const top = y; [inv.kunde, inv.strasse, inv.plzOrt].forEach((s) => { text(s, L, 10.5); y += 14; });
  y = top; inv.kontakt.forEach((s) => { text(s, R, 9.5, { right: true }); y += 13; });
  y += 26; text('Rechnungsdatum: ' + dDate(inv.datum), R, 10, { right: true });
  y += 30; text('Rechnung ' + inv.titel, L, 13, { bold: true });
  y += 18; text(inv.betreff, L, 10);
  y += 26; tableHead();
  for (const e of inv.items) {
    const obj = wrap(e.objekt, 9, cols.beg - cols.obj - 6);
    if (room(obj.length * 12 + 8)) tableHead();
    text(e.nr, cols.pos, 8.5); text(dTime(e.beginn), cols.beg, 8.5); text(dTime(e.ende), cols.end, 8.5);
    text(e.stunden.toLocaleString('de-DE'), cols.std, 9, { right: true }); text(e.lohn.toLocaleString('de-DE', { minimumFractionDigits: 2 }), cols.lohn, 9, { right: true });
    text(euro(e.betrag), R, 9, { right: true });
    obj.forEach((s, i) => { text(s, cols.obj, 9); if (i < obj.length - 1) y += 11; });
    y += 7; line(L, R, 0.85); y += 13;
  }
  room(270);
  y += 8; text('Gesamtdauer / Gesamtbetrag', L, 11, { bold: true });
  text(inv.stunden.toLocaleString('de-DE') + ' Stunden', cols.std, 11, { bold: true, right: true }); text(euro(inv.summe), R, 11, { bold: true, right: true });
  y += 34; para(inv.steuer);
  const due = new Date(inv.datum); due.setDate(due.getDate() + 14);
  y += 14; para(`Bitte überweisen Sie den Betrag in Höhe von ${euro(inv.summe)}`); para(`bis zum ${dDate(due)} auf das folgende Konto:`);
  y += 8; para(inv.iban, { bold: true });
  y += 12; para(inv.dank);
  y += 14; para('Viele Grüße nach ' + inv.ort);
  y += 30; para(inv.unterschrift);

  const objs = ['<</Type/Catalog/Pages 2 0 R>>', '',
    '<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>',
    '<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Bold/Encoding/WinAnsiEncoding>>'];
  const ids = pages.map((p) => {
    const stream = p.join('\n');
    objs.push(`<</Length ${stream.length}>>\nstream\n${stream}\nendstream`);
    objs.push(`<</Type/Page/Parent 2 0 R/MediaBox[0 0 ${W} ${H}]/Resources<</Font<</F1 3 0 R/F2 4 0 R>>>>/Contents ${objs.length} 0 R>>`);
    return objs.length;
  });
  objs[1] = `<</Type/Pages/Count ${ids.length}/Kids[${ids.map((i) => i + ' 0 R').join(' ')}]>>`;
  let pdf = '%PDF-1.4\n'; const offs = [];
  objs.forEach((o, i) => { offs.push(pdf.length); pdf += `${i + 1} 0 obj\n${o}\nendobj\n`; });
  const x = pdf.length;
  pdf += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offs.map((o) => String(o).padStart(10, '0') + ' 00000 n \n').join('')}trailer\n<</Size ${objs.length + 1}/Root 1 0 R>>\nstartxref\n${x}\n%%EOF`;
  return new Blob([Uint8Array.from(pdf, (c) => c.charCodeAt(0))], { type: 'application/pdf' });
}
