// Oberflaeche
const $ = (s) => document.querySelector(s);
const main = $('#main'), bar = $('#bar');
const h = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const S = { wb: null, name: '', xlsx: null, unsaved: false, loadedAt: 0, form: null, sel: new Set() };
const inputDate = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
const inputTime = (d) => `${p2(d.getHours())}:${p2(d.getMinutes())}`;

// Erstellte PDFs merkt sich die App auf dem Geraet
const loadPdfs = async () => (await store('readonly', (s) => s.get('pdfs')).catch(() => null)) || [];
const savePdfs = (list) => store('readwrite', (s) => s.put(list, 'pdfs'));
async function keepPdf(inv, blob) {
  try { await savePdfs([{ inv, blob }, ...(await loadPdfs()).filter((p) => p.inv.titel !== inv.titel)]); } catch { alert('Das PDF konnte nicht in der App gemerkt werden.'); }
}

// Letzte Datei bleibt nur auf dem Geraet (IndexedDB)
function store(mode, fn) {
  return new Promise((ok, fail) => {
    const open = indexedDB.open('rechnungsgenerator', 1);
    open.onupgradeneeded = () => open.result.createObjectStore('f');
    open.onerror = () => fail(open.error);
    open.onsuccess = () => { const tx = open.result.transaction('f', mode), req = fn(tx.objectStore('f')); tx.oncomplete = () => ok(req.result); tx.onerror = () => fail(tx.error); };
  });
}
const remember = () => store('readwrite', (s) => s.put({ name: S.name, blob: S.xlsx, unsaved: S.unsaved, loadedAt: S.loadedAt }, 'last')).catch(() => {});

function screen(html, buttons = []) {
  main.innerHTML = html; bar.innerHTML = '';
  for (const [label, fn, sec] of buttons) {
    const b = document.createElement('button');
    b.className = 'btn' + (sec ? (sec === 'danger' ? ' danger' : ' sec') : ''); b.textContent = label;
    b.onclick = () => Promise.resolve().then(fn).catch((e) => alert(e.message));
    bar.appendChild(b);
  }
  scrollTo(0, 0);
}
const back = (label, fn) => { const b = document.createElement('button'); b.className = 'nav'; b.textContent = '‹ ' + label; b.onclick = fn; main.prepend(b); };

// Teilen-Menue ("In Dateien sichern"), sonst normaler Download
async function saveFile(blob, name) {
  const file = new File([blob], name, { type: blob.type });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file] }); return true; } catch (e) { if (e.name === 'AbortError') return false; }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  return true;
}
async function saveExcel() {
  if (!(await saveFile(S.xlsx, S.name))) return false;
  S.unsaved = false; S.loadedAt = Date.now(); await remember(); return true;
}

// Geladene Excel gilt 10 Minuten als aktuell
const MAX_AGE = 10 * 60e3;
const isFresh = (last) => !!last && Date.now() - (last.loadedAt || 0) < MAX_AGE;
let paintStatus = () => {};
setInterval(() => paintStatus(), 10000);
document.addEventListener('visibilitychange', () => paintStatus());

async function openBuffer(blob, name, unsaved, loadedAt = Date.now()) {
  S.wb = await Workbook.load(await blob.arrayBuffer());
  S.name = name; S.xlsx = blob; S.unsaved = unsaved; S.loadedAt = loadedAt; S.form = null; S.sel.clear();
  await remember();
}

async function start() {
  const last = await store('readonly', (s) => s.get('last')).catch(() => null);
  const count = (await loadPdfs()).length;
  let next = newEntry;
  $('#file').onchange = async (ev) => {
    const f = ev.target.files[0]; ev.target.value = '';
    if (!f) return;
    try { await openBuffer(f, f.name, false); next(); } catch (e) { alert(e.message); }
  };
  const pick = (fn) => { next = fn; $('#file').click(); };
  // Aktuelle (oder noch nicht gesicherte) Daten wiederverwenden, sonst neu aus iCloud holen
  const withExcel = async (fn) => {
    if (!(last && (last.unsaved || isFresh(last)))) return pick(fn);
    await openBuffer(last.blob, last.name, last.unsaved, last.loadedAt || 0); fn();
  };
  const menu = [
    ['＋', 'Neuer Eintrag', 'Einsatz erfassen', () => withExcel(newEntry)],
    ['✎', 'Einträge bearbeiten', 'Ändern oder löschen', () => withExcel(editList)],
    ['€', 'Rechnung erstellen', 'Einsätze auswählen, PDF erzeugen', () => withExcel(() => { S.sel.clear(); choose(); })],
    ['▤', 'Rechnungen einsehen', count ? `${count} gespeicherte PDF` : 'Noch keine PDF gespeichert', listPdfs],
  ];
  screen(`<div class="hero"><img src="icon-512.png" alt=""><h1>Rechnungsgenerator</h1></div>
    <button class="reload" id="update" aria-label="App aktualisieren"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 12a8 8 0 1 1-2.6-5.9"/><path d="M19.5 3v4h-4"/></svg></button>
    <button class="status" id="status"></button>
    ${last && last.unsaved ? '<div class="card"><b>⚠️ Noch nicht in iCloud gesichert</b><div class="chips"><button class="chip on" id="save">Excel sichern</button><button class="chip" id="drop" style="color:var(--danger)">Excel verwerfen</button></div></div>' : ''}
    <div class="card">${menu.map(([i, t, u], n) => `<button class="menu" data-m="${n}"><span class="ico">${i}</span><span class="x"><b>${t}</b><small>${u}</small></span><span class="chev">›</span></button>`).join('')}</div><p class="hint c">Version 26.12.25.7 by Marvin Behrendt</p>`);
  main.querySelectorAll('[data-m]').forEach((b) => (b.onclick = () => Promise.resolve(menu[b.dataset.m][3]()).catch((e) => alert(e.message))));
  if (last && last.unsaved) {
    $('#save').onclick = async () => { S.name = last.name; S.xlsx = last.blob; if (await saveExcel()) start(); };
    $('#drop').onclick = async () => {
      if (!confirm('Excel verwerfen – sicher?\nDie noch nicht gesicherten Änderungen gehen verloren.')) return;
      await store('readwrite', (s) => s.delete('last'));
      S.wb = null; S.xlsx = null; S.unsaved = false; S.loadedAt = 0; S.form = null; S.sel.clear();
      start();
    };
  }
  // Gespeicherte Daten bleiben erhalten, nur die App selbst wird neu geholt
  $('#update').onclick = async () => {
    try { await fetch(location.href, { cache: 'reload' }); } catch { return alert('Keine Internetverbindung.'); }
    location.reload();
  };
  paintStatus = () => {
    const box = $('#status');
    if (!box) return;
    const fresh = isFresh(last), at = last && last.loadedAt ? `${inputTime(new Date(last.loadedAt))} Uhr` : '';
    box.className = 'status ' + (fresh ? 'ok-box' : 'old-box');
    box.innerHTML = `<span class="x"><b>Datenabruf iCloud</b><small>${fresh ? `Aktuell · Stand ${at}` : at ? `Veraltet · Stand ${at} · antippen` : 'Noch nicht geladen · antippen'}</small></span><span class="turn">↻</span>`;
  };
  paintStatus();
  $('#status').onclick = () => {
    if (last && last.unsaved && !confirm('Die noch nicht gesicherten Änderungen gehen verloren. Excel neu aus iCloud laden?')) return;
    pick(start);
  };
}

// ---------- Eintraege bearbeiten / loeschen ----------
const when = (s) => { const d = fromSerial(s); return `${dDate(d)}, ${inputTime(d)} Uhr`; };
function editList() {
  const list = entries(S.wb).reverse();
  screen(`<h1>Einträge</h1><p class="sub">Antippen zum Bearbeiten oder Löschen</p>
    <div class="card">${list.map((e) => `<button class="menu" data-row="${e.row}"><span class="x"><b>${h(e.nr)}</b><small>E-Beginn ${when(e.beginn)}<br>${h(e.objekt)}</small></span><span class="chev">›</span></button>`).join('') || '<div class="hint">Keine Einträge</div>'}</div>`);
  back('Start', start);
  main.querySelectorAll('[data-row]').forEach((b) => (b.onclick = () => editEntry(list.find((e) => e.row === +b.dataset.row))));
}
function editEntry(e) {
  const beginn = fromSerial(e.beginn), ende = fromSerial(e.ende);
  S.form = { edit: e.row, alteNr: e.nr, nr: e.nr, nrManual: true, kunde: e.kunde, objekt: e.objekt, beginn, ende, lohn: e.lohn, km: e.km,
    quelle: '', adresse: addressOf(e.kunde), adresseFuer: e.kunde };
  step1();
}
async function commit() { S.xlsx = await S.wb.save(); S.unsaved = true; await remember(); }
async function removeEntry() {
  const f = S.form;
  if (!confirm(`${f.alteNr} sicher löschen?`)) return;
  deleteEntry(S.wb, f.edit, f.alteNr);
  await commit();
  changed('Gelöscht', f.alteNr);
}
function changed(title, text) {
  screen(`<div class="ok">✓</div><h1 class="c">${title}</h1><p class="sub c">${h(text)}</p>
    <p class="hint c">${S.unsaved ? 'Jetzt noch die Excel sichern: „In Dateien sichern“ → Ordner wählen → „Ersetzen“.' : 'Excel ist gesichert.'}</p>`,
  [['Excel sichern', async () => { if (await saveExcel()) changed(title, text); }], ['Weitere bearbeiten', editList, true], ['Zum Start', start, true]]);
}

// ---------- Gespeicherte Rechnungen ----------
async function listPdfs() {
  const list = await loadPdfs();
  screen(`<h1>Rechnungen</h1><p class="sub">Auf diesem iPhone mit der App erstellt</p>
    <div class="card">${list.map((p, i) => `<button class="menu" data-p="${i}"><span class="x"><b>${h(p.inv.titel)}</b><small>${h(p.inv.kunde)} · ${dDate(p.inv.datum)}</small></span><span class="a">${euro(p.inv.summe)}</span><span class="chev">›</span></button>`).join('') || '<div class="hint">Noch keine. Ab jetzt erstellte PDFs erscheinen hier.</div>'}</div>`);
  back('Start', start);
  main.querySelectorAll('[data-p]').forEach((b) => (b.onclick = () => showPdf(list[b.dataset.p])));
}
function showPdf({ inv, blob }) {
  screen(`<h1>${h(inv.titel)}</h1><p class="sub">${inv.mail ? h(inv.mail) : 'Keine Mail hinterlegt'}</p>${previewHtml(inv)}<button class="nav del">Aus der App entfernen</button>`,
  [['Per Mail versenden', () => sendMail(inv, blob)], ['PDF sichern / teilen', () => saveFile(blob, inv.titel + '.pdf'), true]]);
  back('Rechnungen', listPdfs);
  main.querySelector('.del').onclick = async () => {
    if (!confirm(`${inv.titel} sicher aus der App entfernen? Die Datei in iCloud bleibt.`)) return;
    await savePdfs((await loadPdfs()).filter((p) => p.inv.titel !== inv.titel)); listPdfs();
  };
}

// ---------- Neuer Eintrag ----------
const recent = (list, key, n = 3) => unique([...list].reverse().map((e) => e[key])).slice(0, n);
function defaultsFor(f) {
  if (f.edit) return; // beim Bearbeiten nichts ueberschreiben
  const all = entries(S.wb);
  const ref = [...all].reverse().find((e) => e.objekt === f.objekt) || [...all].reverse().find((e) => e.kunde === f.kunde);
  f.quelle = ref ? ref.objekt : '';
  if (!ref) return;
  f.lohn = ref.lohn; f.km = ref.km;
  const b = fromSerial(ref.beginn), d = new Date();
  f.beginn = new Date(d.getFullYear(), d.getMonth(), d.getDate(), b.getHours(), b.getMinutes());
  f.dauer = ref.stunden; f.ende = new Date(f.beginn.getTime() + ref.stunden * 36e5);
}
// Gespeicherte Kundendaten; fehlt Straße/PLZ/Ort, werden die Felder abgefragt
const known = (name) => customers(S.wb).find((c) => c.name.toLowerCase() === name.trim().toLowerCase());
const needsAddress = (name) => { const c = known(name); return !!name.trim() && !(c && c.strasse && c.plz && c.ort); };
const addressOf = (name) => { const c = known(name) || {}; return { kurz: c.kurz || '', strasse: c.strasse || '', plz: c.plz || '', ort: c.ort || '', mail: '' }; };

function setKunde(f, kunde) {
  if (f.adresseFuer !== kunde) { f.adresse = addressOf(kunde); f.adresseFuer = kunde; }
  f.kunde = kunde;
  const own = entries(S.wb).filter((e) => e.kunde === kunde);
  if (!f.edit) f.objekt = own.length ? mostFrequent(own.map((e) => e.objekt)) : '';
  if (!f.nrManual) f.nr = nextNr(S.wb, kunde, f.beginn.getFullYear());
  defaultsFor(f);
}
function mostFrequent(a) { const c = {}; a.forEach((x) => (c[x] = (c[x] || 0) + 1)); return Object.keys(c).sort((x, y) => c[y] - c[x])[0]; }

function newEntry() {
  const all = entries(S.wb), now = new Date();
  now.setSeconds(0, 0);
  const f = (S.form = { beginn: new Date(now.getFullYear(), now.getMonth(), now.getDate(), 8, 0), dauer: 8, lohn: '', km: '' });
  f.ende = new Date(f.beginn.getTime() + 8 * 36e5);
  const last = all[all.length - 1];
  setKunde(f, last ? last.kunde : (customers(S.wb)[0] || {}).name || '');
  step1();
}

const chips = (key, values, current, labels) => `<div class="chips">${values.map((v, i) => `<button class="chip${v === current ? ' on' : ''}" data-k="${key}" data-v="${h(v)}">${h(labels ? labels[i] : v)}</button>`).join('')}</div>`;

function step1() {
  const f = S.form, all = entries(S.wb);
  const kunden = unique([...all.map((e) => e.kunde), ...customers(S.wb).map((c) => c.name)]);
  const objekte = unique([...all.map((e) => e.objekt), ...objects(S.wb)]);
  const own = all.filter((e) => e.kunde === f.kunde);
  const kChips = unique([...recent(all, 'kunde'), f.kunde]);
  const oChips = unique([f.objekt, ...recent(own, 'objekt'), ...recent(all, 'objekt')]).slice(0, 4);
  const label = (id, text) => `<div class="l lr"><span>${text}</span><button class="pen" data-edit="${id}" aria-label="${text} bearbeiten">✎</button></div>`;
  const nrChips = unique([nextNr(S.wb, f.kunde, f.beginn.getFullYear()), ...kunden.filter((k) => k !== f.kunde && all.some((e) => e.kunde === k)).map((k) => nextNr(S.wb, k, f.beginn.getFullYear()))]).slice(0, 3);
  const lastList = (key) => h(all.slice(-3).reverse().map((e) => e[key]).join(' · ') || '–');
  const select = (id, list) => `<select id="${id}"><option value="">Alle anzeigen …</option>${list.map((x) => `<option>${h(x)}</option>`).join('')}</select>`;
  screen(`<h1>${f.edit ? 'Eintrag bearbeiten' : 'Neue Rechnung'}</h1><p class="sub">${f.edit ? `Zeile ${f.edit}` : `Wird Zeile ${freeRow(S.wb)}`} in „Übersicht“</p>
    <div class="card">${label('nr', 'Re.NR')}<input id="nr" class="big" value="${h(f.nr)}" autocapitalize="characters" autocorrect="off">
      <div class="hint">Letzte 3: ${lastList('nr')}</div>${f.edit ? '' : chips('nr', nrChips, f.nr)}</div>
    <div class="card">${label('kunde', 'Kunde')}<input id="kunde" class="big" value="${h(f.kunde)}" placeholder="Kunde eintippen">${chips('kunde', kChips, f.kunde)}<div id="adr" ${needsAddress(f.kunde) ? '' : 'hidden'}><div class="l adrt">Rechnungsadresse</div>${[['strasse', 'Straße und Hausnummer'], ['plz', 'PLZ'], ['ort', 'Ort'], ['mail', 'Mail für Rechnungen (optional)'], ['kurz', 'Kürzel für Re.NR, z. B. FS (optional)']].map(([k, t]) => `<input class="adr" data-a="${k}" value="${h(f.adresse[k])}" placeholder="${t}" aria-label="${t}"${k === 'plz' ? ' inputmode="numeric"' : ''}${k === 'mail' ? ' type="email" autocapitalize="off"' : ''}>`).join('')}</div>${select('kundeAll', kunden)}<div class="hint">Letzte 3: ${lastList('kunde')}</div></div>
    <div class="card">${label('objekt', 'Objekt')}<input id="objekt" class="big" value="${h(f.objekt)}" placeholder="Objekt eintippen">${chips('objekt', oChips, f.objekt)}${select('objektAll', objekte)}<div class="hint">Letzte 3: ${lastList('objekt')}</div></div>`,
  [['Weiter', () => {
    f.nr = f.nr.trim(); f.objekt = f.objekt.trim(); f.kunde = f.kunde.trim();
    const same = (list, v) => list.find((x) => x.toLowerCase() === v.toLowerCase()) || v;
    f.kunde = same(kunden, f.kunde); f.objekt = same(objekte, f.objekt);
    if (!f.nr || !f.kunde || !f.objekt) throw new Error('Bitte Re.NR, Kunde und Objekt ausfüllen.');
    if (needsAddress(f.kunde) && !['strasse', 'plz', 'ort'].every((k) => String(f.adresse[k]).trim())) throw new Error('Bitte Straße, PLZ und Ort des Kunden eintragen.');
    if (f.adresse.kurz) f.adresse.kurz = f.adresse.kurz.trim().toUpperCase();
    if (duplicate(S.wb, f.nr, f.edit)) throw new Error(`Die Nummer ${f.nr} gibt es schon.`);
    step2();
  }], ...(f.edit ? [['Eintrag löschen', removeEntry, 'danger']] : [])]);
  if (f.edit) back('Einträge', editList); else back('Start', start);
  $('#nr').oninput = (e) => { f.nr = e.target.value; f.nrManual = true; };
  $('#objekt').onchange = (e) => { f.objekt = e.target.value.trim(); defaultsFor(f); };
  $('#objekt').oninput = (e) => { f.objekt = e.target.value; };
  // Stift: Textfeld leeren ist nicht noetig, nur Cursor hinein
  main.querySelectorAll('.pen').forEach((b) => (b.onclick = () => { const i = $('#' + b.dataset.edit); i.focus(); i.select(); }));
  $('#kunde').oninput = (e) => { f.kunde = e.target.value; };
  $('#kunde').onchange = (e) => {
    const typed = e.target.value.trim();
    if (!typed) return;
    const objekt = f.objekt;
    setKunde(f, kunden.find((k) => k.toLowerCase() === typed.toLowerCase()) || typed);
    f.objekt = f.objekt || objekt;
    e.target.value = f.kunde; $('#nr').value = f.nr; $('#objekt').value = f.objekt;
    $('#adr').hidden = !needsAddress(f.kunde);
    main.querySelectorAll('[data-k=kunde]').forEach((c) => c.classList.toggle('on', c.dataset.v === f.kunde));
    main.querySelectorAll('.adr').forEach((i) => (i.value = f.adresse[i.dataset.a]));
  };
  main.querySelectorAll('.adr').forEach((i) => (i.oninput = () => {
    f.adresse[i.dataset.a] = i.value;
    // Kürzel bestimmt die Nummer eines neuen Kunden
    if (i.dataset.a === 'kurz' && !f.nrManual && !entries(S.wb).some((e) => e.kunde === f.kunde)) {
      f.nr = i.value.trim() ? `${f.beginn.getFullYear()}-${i.value.trim().toUpperCase()}-1` : nextNr(S.wb, f.kunde, f.beginn.getFullYear());
      $('#nr').value = f.nr;
    }
  }));
  $('#kundeAll').onchange = (e) => { if (e.target.value) { setKunde(f, e.target.value); step1keep(); } };
  $('#objektAll').onchange = (e) => { if (e.target.value) { f.objekt = e.target.value; defaultsFor(f); step1keep(); } };
  main.querySelectorAll('.chip').forEach((c) => (c.onclick = () => {
    const { k, v } = c.dataset;
    if (k === 'kunde') setKunde(f, v);
    else if (k === 'objekt') { f.objekt = v; defaultsFor(f); }
    else { f.nr = v; f.nrManual = true; }
    step1keep();
  }));
}
// neu zeichnen ohne nach oben zu springen
function step1keep() { setTimeout(() => { const y = scrollY; step1(); scrollTo(0, y); }, 0); }

const hours = () => round2((S.form.ende - S.form.beginn) / 36e5);
function step2() {
  const f = S.form, all = entries(S.wb);
  const rates = unique([f.lohn, ...recent(all, 'lohn', 4)]).slice(0, 4);
  const src = f.quelle ? `<span class="tag">zuletzt ${h(f.quelle)}</span>` : '';
  screen(`<h1>Einsatz</h1><p class="sub">${h(f.nr)} · ${h(f.objekt)}</p>
    <div class="card"><div class="line"><b>E-Beginn</b><span><input type="date" id="bd" value="${inputDate(f.beginn)}"><input type="time" id="bt" value="${inputTime(f.beginn)}"></span></div>
      <div class="line"><b>E-Ende</b><span><input type="date" id="ed" value="${inputDate(f.ende)}"><input type="time" id="et" value="${inputTime(f.ende)}"></span></div>
      <div class="chips">${[24, 12, 8, 6].map((n) => `<button class="chip" data-h="${n}">${n} h</button>`).join('')}</div></div>
    <div class="card"><div class="l">Stundenlohn (€) ${src}</div><input id="lohn" class="big" inputmode="decimal" value="${h(String(f.lohn).replace('.', ','))}">
      <div class="chips">${rates.filter((r) => r !== '').map((r) => `<button class="chip" data-r="${r}">${r} €</button>`).join('')}</div></div>
    <div class="card"><div class="l">Kilometer ${src}</div><input id="km" class="big" inputmode="decimal" value="${h(String(f.km).replace('.', ','))}"><div class="hint" id="kmh"></div></div>
    <div class="card"><div class="sum"><span id="std"></span><b id="total"></b></div></div>`,
  [[f.edit ? 'Änderungen speichern' : 'In Excel eintragen', async () => {
    read();
    if (!(hours() > 0)) throw new Error('E-Ende muss nach E-Beginn liegen.');
    if (!(f.lohn > 0)) throw new Error('Bitte den Stundenlohn eintragen.');
    if (!(f.km >= 0)) throw new Error('Bitte die Kilometer eintragen (0 ist möglich).');
    const row = f.edit ? updateEntry(S.wb, f.edit, f.alteNr, f) : addEntry(S.wb, f);
    await commit();
    if (f.edit) changed('Gespeichert', f.nr); else done(row);
  }], ...(f.edit ? [['Eintrag löschen', removeEntry, 'danger']] : [])]);
  back('Zurück', () => { read(); step1(); });
  const dt = (d, t) => new Date(`${d}T${t || '00:00'}`);
  const dec = (v) => (v.trim() === '' ? '' : Number(v.trim().replace(',', '.')));
  function read() {
    const b = dt($('#bd').value, $('#bt').value), e = dt($('#ed').value, $('#et').value);
    if (!isNaN(b)) f.beginn = b; if (!isNaN(e)) f.ende = e;
    f.lohn = dec($('#lohn').value); f.km = dec($('#km').value);
  }
  function calc() {
    read();
    $('#std').textContent = `${hours().toLocaleString('de-DE')} Stunden`;
    $('#total').textContent = euro(Math.max(0, hours()) * (f.lohn || 0));
    $('#kmh').textContent = `Kosten 0,30 €/km = ${euro((f.km || 0) * 0.3)}`;
  }
  const setEnd = (n) => { const e = new Date(f.beginn.getTime() + n * 36e5); $('#ed').value = inputDate(e); $('#et').value = inputTime(e); calc(); };
  main.querySelectorAll('input').forEach((i) => (i.oninput = calc));
  // Beginn verschieben nimmt das Ende mit
  ['#bd', '#bt'].forEach((id) => ($(id).oninput = () => { const n = hours(); read(); setEnd(n > 0 ? n : 8); }));
  main.querySelectorAll('[data-h]').forEach((c) => (c.onclick = () => { read(); setEnd(+c.dataset.h); }));
  main.querySelectorAll('[data-r]').forEach((c) => (c.onclick = () => { $('#lohn').value = c.dataset.r.replace('.', ','); calc(); }));
  calc();
}

function done(row) {
  const f = S.form;
  screen(`<div class="ok">✓</div><h1 class="c">Eingetragen</h1><p class="sub c">Zeile ${row} in „Übersicht“</p>
    <div class="card">${[['Re.NR', f.nr], ['Kunde', f.kunde], ['Objekt', f.objekt], ['Betrag', euro(hours() * f.lohn)]].map(([a, b]) => `<div class="line"><span>${a}</span><b>${h(b)}</b></div>`).join('')}</div>
    <p class="hint c">„Nächste Rechnung“ sichert zuerst die Excel: „In Dateien sichern“ → Ordner wählen → „Ersetzen“.</p>`,
  [['Nächste Rechnung', async () => { if (await saveExcel()) newEntry(); }, true], ['Rechnung als PDF', () => { S.sel = new Set([f.nr]); choose(); }]]);
}

// ---------- Rechnung als PDF ----------
function choose() {
  const all = entries(S.wb), now = new Date();
  const months = [0, 1].map((i) => new Date(now.getFullYear(), now.getMonth() - i, 1));
  const picked = () => all.filter((e) => S.sel.has(e.nr));
  const kunde = (picked()[0] || {}).kunde;
  const groups = months.map((m) => {
    const list = all.filter((e) => { const d = fromSerial(e.beginn); return d.getFullYear() === m.getFullYear() && d.getMonth() === m.getMonth(); }).reverse();
    return `<div class="l m">${m.toLocaleDateString('de-DE', { month: 'long', year: 'numeric' })}</div><div class="card">${list.map((e) => {
      const d = fromSerial(e.beginn), off = kunde && e.kunde !== kunde;
      return `<label class="it${off ? ' off' : ''}"><input type="checkbox" value="${h(e.nr)}" ${S.sel.has(e.nr) ? 'checked' : ''} ${off ? 'disabled' : ''}>
        <span class="x"><b>${h(e.nr)}</b> · ${h(e.objekt)}<small>${p2(d.getDate())}.${p2(d.getMonth() + 1)}. · ${e.stunden.toLocaleString('de-DE')} h · ${h(e.kunde)}</small></span>
        <span class="a">${euro(e.betrag)}${e.bezahlt ? '<br><span class="tag green">bezahlt</span>' : ''}</span></label>`;
    }).join('') || '<div class="hint">Keine Einsätze</div>'}</div>`;
  }).join('');
  screen(`<h1>Rechnung erstellen</h1><p class="sub">Nur ein Kunde pro Rechnung</p>${groups}
    <div class="card"><div class="sum"><span>${picked().length} ausgewählt</span><b>${euro(picked().reduce((s, e) => s + e.betrag, 0))}</b></div></div>`,
  [['Weiter zur Vorschau', preview]]);
  back('Start', start);
  main.querySelectorAll('input[type=checkbox]').forEach((c) => (c.onchange = () => {
    if (c.checked) S.sel.add(c.value); else S.sel.delete(c.value);
    const y = scrollY; choose(); scrollTo(0, y);
  }));
}

function previewHtml(inv) {
  const rows = inv.items.map((e) => `<tr><td>${h(e.nr)}</td><td>${h(e.objekt)}</td><td>${dTime(e.beginn)}</td><td>${dTime(e.ende)}</td><td>${e.stunden.toLocaleString('de-DE')}</td><td class="r">${euro(e.betrag)}</td></tr>`).join('');
  return `<div class="a4"><div class="between big2"><b>${h(inv.name)}</b><b>${h(inv.kopf)}</b></div><div class="from">${h(inv.absender)}</div>
    <div class="between"><div>${h(inv.kunde)}<br>${h(inv.strasse)}<br>${h(inv.plzOrt)}</div><div class="r">${inv.kontakt.map(h).join('<br>')}</div></div>
    <p class="r">Rechnungsdatum: ${dDate(inv.datum)}</p><p><b>Rechnung ${h(inv.titel)}</b><br>${h(inv.betreff)}</p>
    <table><tr><th>Pos.</th><th>Objekt</th><th>Beginn</th><th>Ende</th><th>Std.</th><th class="r">Betrag</th></tr>${rows}</table>
    <div class="between"><b>Gesamt</b><b>${inv.stunden.toLocaleString('de-DE')} Stunden</b><b>${euro(inv.summe)}</b></div>
    <p>${h(inv.steuer)}</p><p>Bitte überweisen Sie den Betrag in Höhe von ${euro(inv.summe)} innerhalb von 14 Tagen auf das folgende Konto:<br><b>${h(inv.iban)}</b></p><p>${h(inv.dank)}</p><p>Viele Grüße nach ${h(inv.ort)}<br><br>${h(inv.unterschrift)}</p></div>`;
}

async function preview() {
  const inv = buildInvoice(S.wb, [...S.sel], new Date());
  S.xlsx = await S.wb.save(); S.unsaved = true; await remember();
  const pdf = makePdf(inv);
  screen(`<h1>${h(inv.titel)}</h1><p class="sub">Nummern stehen in „Rechnungen“, Spalte J</p>
    ${inv.strasse && inv.ort ? '' : '<div class="card">⚠️ Zu diesem Kunden fehlt die Adresse. Trag sie im Blatt „Kunden“ ein und lade die Excel neu.</div>'}
    ${previewHtml(inv)}`,
  [['Jetzt erstellen', async () => { if (await saveFile(pdf, inv.titel + '.pdf')) { await keepPdf(inv, pdf); finished(inv, pdf); } }]]);
  back('Auswahl', choose);
}

// Web-Apps dürfen bei einem Anhang den Empfänger nicht vorausfüllen: Adresse kopieren, PDF an Mail übergeben
async function sendMail(inv, pdf) {
  if (inv.mail && navigator.clipboard) navigator.clipboard.writeText(inv.mail).catch(() => {});
  const subject = `Rechnung ${inv.titel}`;
  const text = `Guten Tag,\n\nanbei die Rechnung ${inv.titel} über ${euro(inv.summe)}.\n\nViele Grüße\n${inv.name}`;
  const file = new File([pdf], inv.titel + '.pdf', { type: 'application/pdf' });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file], title: subject, text }); return; } catch (e) { if (e.name === 'AbortError') return; }
  }
  location.href = `mailto:${encodeURIComponent(inv.mail).replace('%40', '@')}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(text)}`;
}

function finished(inv, pdf) {
  screen(`<div class="ok">✓</div><h1 class="c">PDF erstellt</h1><p class="sub c">${h(inv.titel)}.pdf · ${euro(inv.summe)}</p>
    <div class="card"><div class="l">Mail an ${h(inv.kunde)}</div>${inv.mail
    ? `<b>${h(inv.mail)}</b><div class="hint">Wird beim Versenden kopiert: „Mail“ wählen, ins Feld „An“ tippen, „Einsetzen“.</div>`
    : '<div class="hint">⚠️ Im Blatt „Kunden“ steht keine Mail für Rechnungen.</div>'}</div>
    <p class="hint c" id="xl">${S.unsaved ? 'Danach noch die Excel sichern, damit Eintrag und Spalte J in iCloud stehen.' : 'Excel ist gesichert.'}</p>`,
  [['Per Mail versenden', () => sendMail(inv, pdf)], ['Excel sichern', async () => { if (await saveExcel()) finished(inv, pdf); }, true], ['Nächste Rechnung', newEntry, true]]);
  back('Start', start);
}

if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
start();
