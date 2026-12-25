// Rechnungslogik: Zeilen lesen, Vorschlaege, eintragen. Enthaelt keine persoenlichen Daten.
const EPOCH = Date.UTC(1899, 11, 30);
const toSerial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()) - EPOCH) / 864e5;
const fromSerial = (s) => { const d = new Date(EPOCH + Math.round(s * 1440) * 6e4); return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes()); };
const round2 = (n) => Math.round((n + Number.EPSILON) * 100) / 100;
const num = (v) => (typeof v === 'number' ? v : 0);
const OV = 'Übersicht', RE = 'Rechnungen';

function entries(wb) {
  const list = [];
  for (let r = 3; r <= 1000; r++) {
    const nr = String(wb.get(OV, 'A' + r)).trim();
    if (!nr) continue;
    const g = (c) => wb.get(OV, c + r);
    const beginn = num(g('D')), ende = num(g('E')), lohn = num(g('G')), soza = num(g('V')) * num(g('W'));
    list.push({ row: r, nr, kunde: String(g('B')), objekt: String(g('C')), beginn, ende, lohn, km: num(g('I')), soza,
      stunden: round2((ende - beginn) * 24), betrag: round2((ende - beginn) * 24 * lohn + soza), bezahlt: /^ja$/i.test(String(g('S')).trim()) });
  }
  return list;
}

function customers(wb) {
  const list = [];
  for (let r = 3; r <= 200; r++) {
    const name = String(wb.get('Kunden', 'B' + r)).trim();
    if (name && name !== 'Kunden') list.push({ name, kurz: String(wb.get('Kunden', 'C' + r)).trim(), strasse: String(wb.get('Kunden', 'D' + r)), plz: String(wb.get('Kunden', 'E' + r)), ort: String(wb.get('Kunden', 'F' + r)),
      mail: ['G', 'H', 'I'].map((c) => String(wb.get('Kunden', c + r)).trim()).find((v) => v.includes('@')) || '' });
  }
  return list;
}

const unique = (a) => [...new Set(a.filter(Boolean))];
function objects(wb) {
  const list = [];
  for (let r = 3; r <= 300; r++) list.push(String(wb.get('Objekte', 'C' + r)).trim());
  return unique(list);
}

const parseNr = (nr) => { const m = /^(\d{4})-(.+)-(\d+)$/.exec(nr); return m && { jahr: +m[1], kurz: m[2], n: +m[3] }; };
function kurzFor(wb, kunde) {
  const last = entries(wb).filter((e) => e.kunde === kunde).map((e) => parseNr(e.nr)).filter(Boolean).pop();
  if (last) return last.kurz;
  const c = customers(wb).find((x) => x.name === kunde);
  if (c && c.kurz) return c.kurz;
  return kunde.split(/[^A-Za-zÄÖÜäöü0-9]+/).filter(Boolean).map((w) => w[0]).join('').toUpperCase().slice(0, 3) || 'RE';
}
function nextNr(wb, kunde, jahr) {
  const kurz = kurzFor(wb, kunde);
  const max = Math.max(0, ...entries(wb).map((e) => parseNr(e.nr)).filter((p) => p && p.jahr === jahr && p.kurz === kurz).map((p) => p.n));
  return `${jahr}-${kurz}-${max + 1}`;
}

function freeRow(wb) {
  for (let r = 3; r <= 1000; r++) if (['A', 'B', 'C', 'D'].every((c) => wb.get(OV, c + r) === '')) return r;
  throw new Error('In „Übersicht“ ist keine Zeile mehr frei.');
}

// Neuen Begriff unter den letzten Eintrag einer Spalte setzen, falls er noch fehlt
function addToList(wb, sheet, col, first, value) {
  let last = first - 1;
  for (let r = first; r <= 500; r++) {
    const v = String(wb.get(sheet, col + r)).trim();
    if (v.toLowerCase() === value.toLowerCase()) return r;
    if (v) last = r;
  }
  const cell = wb.ensure(sheet, col + (last + 1)), above = wb.cell(sheet, col + last);
  if (!cell.getAttribute('s') && above && above.getAttribute('s')) cell.setAttribute('s', above.getAttribute('s'));
  wb.set(sheet, col + (last + 1), value);
  return last + 1;
}

// Blatt „Kunden“: C Kurz, D Straße, E PLZ, F Ort, G Mail
function saveCustomer(wb, name, a = {}) {
  const r = addToList(wb, 'Kunden', 'B', 3, name);
  [['C', a.kurz], ['D', a.strasse], ['E', a.plz], ['F', a.ort], ['G', a.mail]].forEach(([col, v]) => {
    v = String(v || '').trim();
    if (!v || String(wb.get('Kunden', col + r)).trim()) return;
    const cell = wb.ensure('Kunden', col + r), above = wb.cell('Kunden', col + (r - 1));
    if (!cell.getAttribute('s') && above && above.getAttribute('s')) cell.setAttribute('s', above.getAttribute('s'));
    wb.set('Kunden', col + r, col === 'E' && /^[1-9]\d{4}$/.test(v) ? Number(v) : v);
  });
}

// Formelergebnisse einer Zeile neu berechnen (fuer die Vorschau ohne Excel)
function calcRow(wb, r) {
  const g = (c) => num(wb.get(OV, c + r));
  const dauer = g('E') - g('D'), soza = g('V') * g('W');
  const gesamt = round2(g('G') * dauer * 24 + soza), jkm = round2(g('I') * 0.3), kosten = round2(jkm + g('K') + g('L'));
  const name = String(wb.get(OV, 'B' + r)), k = customers(wb).find((c) => c.name === name) || {};
  wb.formula(OV, 'F' + r, `E${r}-D${r}`, dauer);
  wb.formula(OV, 'H' + r, `G${r}*F${r}*24+(V${r}*W${r})`, gesamt);
  wb.formula(OV, 'J' + r, `I${r}*0.3`, jkm);
  wb.formula(OV, 'M' + r, `L${r}+K${r}+J${r}`, kosten);
  wb.formula(OV, 'N' + r, `H${r}-M${r}`, round2(gesamt - kosten));
  [['O', 3, k.strasse], ['P', 4, k.plz], ['Q', 5, k.ort]].forEach(([c, i, v]) => wb.formula(OV, c + r, `VLOOKUP($B${r},Kunden!$B:$G,${i},FALSE)`, v || ''));
  wb.formula(OV, 'X' + r, `W${r}*V${r}`, soza);
}

function writeRow(wb, r, e) {
  saveCustomer(wb, e.kunde, e.adresse);
  addToList(wb, 'Objekte', 'C', 3, e.objekt);
  wb.set(OV, 'A' + r, e.nr); wb.set(OV, 'B' + r, e.kunde); wb.set(OV, 'C' + r, e.objekt);
  wb.set(OV, 'D' + r, toSerial(e.beginn)); wb.set(OV, 'E' + r, toSerial(e.ende)); wb.set(OV, 'G' + r, e.lohn); wb.set(OV, 'I' + r, e.km);
  calcRow(wb, r);
}

const duplicate = (wb, nr, row) => entries(wb).some((x) => x.nr === nr && x.row !== row);

function addEntry(wb, e) {
  if (duplicate(wb, e.nr)) throw new Error(`Die Nummer ${e.nr} gibt es schon.`);
  const r = freeRow(wb);
  // Format der Zeile darueber uebernehmen, falls Zellen noch keins haben
  for (const c of 'ABCDEFGHIJMNOPQX') {
    const cell = wb.ensure(OV, c + r), above = wb.cell(OV, c + (r - 1));
    if (!cell.getAttribute('s') && above && above.getAttribute('s')) cell.setAttribute('s', above.getAttribute('s'));
  }
  writeRow(wb, r, e);
  return r;
}

// Auswahl in „Rechnungen“ J8:J38 anpassen (umbenannte oder geloeschte Nummer)
function replaceSelected(wb, nr, neu) {
  const list = [];
  for (let i = 8; i <= 38; i++) list.push(String(wb.get(RE, 'J' + i)));
  if (!list.includes(nr)) return;
  const next = list.map((x) => (x === nr ? neu : x)).filter(Boolean);
  for (let i = 0; i < 31; i++) wb.set(RE, 'J' + (8 + i), next[i] || null);
}

// Zeile pruefen: steht dort noch der erwartete Eintrag?
function checkRow(wb, row, nr) {
  if (String(wb.get(OV, 'A' + row)).trim() !== nr) throw new Error('Der Eintrag wurde nicht gefunden. Bitte die Excel neu laden.');
}

function updateEntry(wb, row, alteNr, e) {
  checkRow(wb, row, alteNr);
  if (duplicate(wb, e.nr, row)) throw new Error(`Die Nummer ${e.nr} gibt es schon.`);
  writeRow(wb, row, e);
  if (e.nr !== alteNr) replaceSelected(wb, alteNr, e.nr);
  return row;
}

// Eintrag entfernen und die folgenden Zeilen nachruecken, damit keine Luecke bleibt
function deleteEntry(wb, row, nr) {
  checkRow(wb, row, nr);
  const last = Math.max(...entries(wb).map((e) => e.row));
  const inputs = ['A', 'B', 'C', 'D', 'E', 'G', 'I', 'K', 'L', 'R', 'S', 'T', 'U', 'V', 'W'];
  for (let r = row; r <= last; r++) {
    for (const c of inputs) {
      const from = r < last ? wb.cell(OV, c + (r + 1)) : null;
      if (!from && !wb.cell(OV, c + r)) continue;
      const to = wb.ensure(OV, c + r);
      to.removeAttribute('t'); while (to.firstChild) to.firstChild.remove();
      if (!from) continue;
      ['s', 't'].forEach((n) => from.hasAttribute(n) && to.setAttribute(n, from.getAttribute(n)));
      [...from.childNodes].forEach((x) => to.appendChild(x.cloneNode(true)));
    }
    calcRow(wb, r);
  }
  wb.dirty.add(wb.sheets[OV]);
  replaceSelected(wb, nr, '');
}

function invoiceTitle(nrs) {
  const p = nrs.map(parseNr);
  if (nrs.length > 1 && p.every((x) => x && x.jahr === p[0].jahr && x.kurz === p[0].kurz)) {
    const n = p.map((x) => x.n), min = Math.min(...n), max = Math.max(...n);
    if (max - min + 1 === n.length) return `${p[0].jahr}-${p[0].kurz}-${min}-${max}`;
  }
  return nrs.join('-');
}

// Auswahl in „Rechnungen“ J8:J38 und Rechnungsdatum H13 eintragen, Rechnungsdaten zurueckgeben.
function buildInvoice(wb, nrs, today) {
  const all = entries(wb);
  const items = nrs.map((n) => all.find((e) => e.nr === n)).sort((a, b) => a.beginn - b.beginn);
  if (!items.length) throw new Error('Keine Rechnung ausgewählt.');
  if (items.length > 31) throw new Error('Höchstens 31 Einsätze pro Rechnung.');
  if (unique(items.map((e) => e.kunde)).length > 1) throw new Error('Nur ein Kunde pro Rechnung.');
  for (let i = 0; i < 31; i++) wb.set(RE, 'J' + (8 + i), items[i] ? items[i].nr : null);
  const datum = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  wb.set(RE, 'H13', toSerial(datum));
  const k = customers(wb).find((c) => c.name === items[0].kunde) || { strasse: '', plz: '', ort: '' };
  const t = (ref) => String(wb.get(RE, ref));
  return {
    titel: invoiceTitle(items.map((e) => e.nr)), datum, items,
    stunden: round2(items.reduce((s, e) => s + e.stunden, 0)), summe: round2(items.reduce((s, e) => s + e.betrag, 0)),
    kunde: k.name || items[0].kunde, mail: k.mail || '', strasse: k.strasse, plzOrt: `${k.plz} ${k.ort}`.trim(), ort: k.ort,
    name: t('B2'), kopf: t('F2') || 'RECHNUNG', absender: t('B5'), kontakt: ['F8', 'F9', 'F10', 'F11'].map(t),
    betreff: t('B15'), steuer: t('B52'), iban: t('B58'), dank: t('B60'), unterschrift: t('B65'),
  };
}
