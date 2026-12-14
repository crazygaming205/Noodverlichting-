/**
 * Noodverlichting controle – backend voor de Google Sheet.
 * Plak dit volledige bestand in een nieuw project op script.google.com
 * (of via Extensies > Apps Script in de Google Sheet).
 *
 * PAS ALLEEN DEZE REGEL AAN: de pincode voor je ploeg.
 */
const PIN = '1234';

/* ---------- hieronder niets wijzigen ---------- */
const SHEET_ID = '10ML4Sn-wKut4ZwIgRKOLl7yQIspHJ4rsQOq5Yrm31_M';
const ss_ = () => SpreadsheetApp.openById(SHEET_ID);
const TZ = 'Europe/Brussels';
const L_HEAD = ['ID', 'Zone', 'Code', 'Plaats', 'Status', 'Laatste controle', 'Door', 'Opmerking', 'Foto', 'Tijdstempel'];
const H_HEAD = ['Datum', 'Zone', 'Code', 'Status', 'Hersteld', 'Door', 'Opmerking', 'Foto', 'Lamp ID', 'Actie ID', 'Tijdstempel', 'Soort test'];
const I_HEAD = ['Ronde gestart', 'Door', 'Tijdstempel', 'Soort test', 'Afgesloten', 'Afgesloten door', 'Tijdstempel afgesloten'];
const R_HEAD = ['Gestart', 'Soort test', 'Gestart door', 'Afgesloten', 'Afgesloten door', 'Lampen', 'Gecontroleerd', 'Groen', 'Rood', 'Tijdstempel start'];

// Gegevens overgezet uit de eerste versie van de app (14/12/2026)
const SEED_LAMPS = [
  ['mxmyy2rpekonft', 'Machinekamer 1', '1', 'Boven ingang elekbord gang', 'groen', 1797234437381, 'Jochen', ''],
  ['mxmyxrsz0efkkc', 'Machinekamer 1', '2', 'Boven deur B10', 'groen', 1797234438029, 'Jochen', ''],
  ['mxmyxae55m0lza', 'Machinekamer 1', '3', 'Boven B9', 'groen', 1797234438361, 'Jochen', ''],
  ['mxmywz2dbgnz8i', 'Machinekamer 1', '4', 'Boven deur B5', 'groen', 1797234439377, 'Jochen', ''],
  ['mxmywq6xo8xda4', 'Machinekamer 1', '5', 'Boven B5', 'groen', 1797234439609, 'Jochen', ''],
  ['mxmyu2is2hylds', 'Machinekamer 1', '6', 'Gang elekbord boven B1', 'groen', 1797234440824, 'Jochen', ''],
  ['mxmytkb5seft0n', 'Machinekamer 1', '7', 'Boven nooddeur', 'groen', 1797234441262, 'Jochen', ''],
  ['mxmyt43h4duvrk', 'Machinekamer 1', '8', 'Boven C13', 'rood', 1797234434274, 'Jochen', 'Rood lampje brand op armatuur'],
  ['mxmysu21pnrh5w', 'Machinekamer 1', '9', 'Boven deur van C13 naar C8', 'groen', 1797234443270, 'Jochen', ''],
  ['mxmys75ssmu922', 'Machinekamer 1', '10', 'Boven deur om naar C13 te gaan', 'groen', 1797234443717, 'Jochen', ''],
  ['mxmyrqlx3zamur', 'Machinekamer 1', '11', 'Boven deur ingang', 'groen', 1797234444203, 'Jochen', ''],
  ['mxmz36vsrcfqdh', 'Lokaal ijsbak 3', '1', 'Boven ingang', 'groen', 1797234622042, 'Jochen', ''],
  ['mxmz4gsvamrsfe', 'Buco lokaal', '1', 'Boven deur', 'groen', 1797234720391, 'Jochen', ''],
  ['mxmz6c285opcqb', 'LS3', '1', 'Boven ingang', 'groen', 1797234770453, 'Jochen', ''],
  ['mxmz8bjrr0tjd6', 'Hs3', '1', 'Boven ingang', 'groen', 1797234860202, 'Jochen', ''],
  ['mxmzb65smiqsli', 'WBH', '1', 'Boven RO', 'groen', 1797235044101, 'Jochen', ''],
  ['mxmzbw2pj6cmwx', 'WBH', '2', 'Boven ontharder 1.1', 'groen', 1797235044383, 'Jochen', '']
];

function sheet_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
const fmt_ = t => t ? Utilities.formatDate(new Date(Number(t)), TZ, 'dd/MM/yyyy HH:mm') : '';

function setup_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ready')) return;
  const ls = sheet_('Lampen', L_HEAD), hs = sheet_('Historiek', H_HEAD);
  ls.getRange('C:C').setNumberFormat('@'); hs.getRange('C:C').setNumberFormat('@');
  sheet_('Instellingen', I_HEAD);
  if (ls.getLastRow() < 2) {
    ls.getRange(2, 1, SEED_LAMPS.length, L_HEAD.length).setValues(
      SEED_LAMPS.map(r => [r[0], r[1], r[2], r[3], r[4], fmt_(r[5]), r[6], r[7], '', r[5]]));
    const hist = SEED_LAMPS.slice().sort((a, b) => a[5] - b[5]).map(r =>
      [fmt_(r[5]), r[1], r[2], r[4], '', r[6], r[7], '', r[0], 'seed-' + r[0], r[5]]);
    hs.getRange(2, 1, hist.length, H_HEAD.length).setValues(hist);
  }
  const def = ss_().getSheetByName('Blad1') || ss_().getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss_().getSheets().length > 1) ss_().deleteSheet(def);
  props.setProperty('ready', '1');
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Noodverlichting foto\'s');
  props.setProperty('folder', f.getId());
  return f;
}

// Toegelaten gebruikers: tabblad "Gebruikers", kolom A (vanaf rij 2)
function users_() {
  const sh = sheet_('Gebruikers', ['Naam']);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
}
function user_(name) {
  const n = String(name || '').trim().toLowerCase();
  return users_().find(u => u.toLowerCase() === n) || null;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  const ls = sheet_('Lampen', L_HEAD), hs = sheet_('Historiek', H_HEAD), is = sheet_('Instellingen', I_HEAD);
  const lv = ls.getLastRow() > 1 ? ls.getRange(2, 1, ls.getLastRow() - 1, L_HEAD.length).getValues() : [];
  const lamps = lv.filter(r => r[0]).map(r => ({
    id: String(r[0]), zone: String(r[1]), code: String(r[2]), place: String(r[3]), status: String(r[4]),
    by: String(r[6]), note: String(r[7]), photo: String(r[8]), at: Number(r[9]) || 0
  }));
  const n = hs.getLastRow() - 1, take = Math.min(n, 500);
  const hv = take > 0 ? hs.getRange(hs.getLastRow() - take + 1, 1, take, H_HEAD.length).getValues() : [];
  const log = hv.reverse().map(r => ({
    zone: String(r[1]), code: String(r[2]), status: String(r[3]), fixed: r[4] === 'ja',
    by: String(r[5]), note: String(r[6]), photo: String(r[7]), lamp: String(r[8]), opId: String(r[9]),
    at: Number(r[10]) || 0, type: String(r[11] || '')
  }));
  const rv = is.getLastRow() > 1 ? is.getRange(2, 1, 1, 7).getValues()[0] : null;
  const round = rv ? { start: Number(rv[2]) || 0, by: String(rv[1]), type: String(rv[3] || ''),
    closed: Number(rv[6]) || 0, closedBy: String(rv[5] || '') } : { start: 0 };
  return { ok: true, lamps, log, round };
}

function doGet(e) {
  try {
    setup_();
    const p = e.parameter || {};
    if (String(p.pin) !== PIN) return out_({ ok: false, error: 'pin' });
    if (p.a === 'users') return out_({ ok: true, users: users_() });
    if (!user_(p.user)) return out_({ ok: false, error: 'user' });
    if (p.a === 'photo') {
      const f = DriveApp.getFileById(p.id);
      return out_({ ok: true, data: Utilities.base64Encode(f.getBlob().getBytes()), type: f.getMimeType() });
    }
    return out_(readAll_());
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    setup_();
    const b = JSON.parse(e.postData.contents);
    if (String(b.pin) !== PIN) return out_({ ok: false, error: 'pin' });
    const who = user_(b.user);
    if (!who) return out_({ ok: false, error: 'user' });
    (b.ops || []).forEach(op => { if ('by' in op) op.by = who; });
    lock.waitLock(20000);
    const results = (b.ops || []).map(op => { try { return apply_(op); } catch (err) { return { id: op.opId, ok: false, error: String(err) }; } });
    SpreadsheetApp.flush();
    return out_({ ok: true, results });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function apply_(op) {
  const ls = sheet_('Lampen', L_HEAD), hs = sheet_('Historiek', H_HEAD);
  const ids = ls.getLastRow() > 1 ? ls.getRange(2, 1, ls.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
  const rowOf = id => { const i = ids.indexOf(id); return i < 0 ? 0 : i + 2; };

  if (op.t === 'status') {
    // al verwerkt? (bv. opnieuw verstuurd na verbindingsverlies)
    const done = hs.getLastRow() > 1 && hs.getRange(2, 10, hs.getLastRow() - 1, 1)
      .createTextFinder(op.opId).matchEntireCell(true).findNext();
    if (done) return { id: op.opId, ok: true };
    const row = rowOf(op.lamp);
    if (!row) return { id: op.opId, ok: true, skipped: 'lamp bestaat niet meer' };
    const cur = ls.getRange(row, 1, 1, L_HEAD.length).getValues()[0];
    let photo = '';
    if (op.photo) {
      const blob = Utilities.newBlob(Utilities.base64Decode(op.photo), 'image/jpeg',
        `${cur[1]} - ${cur[2]} - ${Utilities.formatDate(new Date(op.at), TZ, 'yyyy-MM-dd HHmm')}.jpg`);
      photo = folder_().createFile(blob).getId();
    }
    // laatste controle wint: een oudere offline-actie overschrijft geen nieuwere status
    if (op.at >= (Number(cur[9]) || 0)) {
      ls.getRange(row, 5, 1, 6).setValues([[op.status, fmt_(op.at), op.by, op.note || '', photo, op.at]]);
    }
    hs.appendRow([fmt_(op.at), cur[1], cur[2], op.status, op.fixed ? 'ja' : '', op.by, op.note || '', photo, op.lamp, op.opId, op.at, op.type || '']);
    return { id: op.opId, ok: true };
  }
  if (op.t === 'add') {
    if (rowOf(op.lamp)) return { id: op.opId, ok: true };
    ls.appendRow([op.lamp, op.zone, op.code, op.place || '', '', '', '', '', '', 0]);
    return { id: op.opId, ok: true };
  }
  if (op.t === 'del') {
    const row = rowOf(op.lamp);
    if (row) ls.deleteRow(row);
    return { id: op.opId, ok: true };
  }
  if (op.t === 'renameZone') {
    const from = String(op.from), to = String(op.to).trim();
    if (!to) return { id: op.opId, ok: false, error: 'lege naam' };
    [ls, hs].forEach(sh => {
      if (sh.getLastRow() < 2) return;
      const r = sh.getRange(2, 2, sh.getLastRow() - 1, 1), v = r.getValues();
      let changed = false;
      v.forEach(x => { if (String(x[0]) === from) { x[0] = to; changed = true; } });
      if (changed) r.setValues(v);
    });
    return { id: op.opId, ok: true };
  }
  if (op.t === 'round') {
    sheet_('Instellingen', I_HEAD).getRange(2, 1, 1, 7).setValues([[fmt_(op.at), op.by, op.at, op.type || '', '', '', '']]);
    sheet_('Rondes', R_HEAD).appendRow([fmt_(op.at), op.type || '', op.by, '', '', '', '', '', '', op.at]);
    return { id: op.opId, ok: true };
  }
  if (op.t === 'closeRound') {
    const is = sheet_('Instellingen', I_HEAD);
    const cur = is.getLastRow() > 1 ? is.getRange(2, 1, 1, 7).getValues()[0] : null;
    if (!cur || Number(cur[2]) !== Number(op.start)) return { id: op.opId, ok: true, skipped: 'andere ronde' };
    is.getRange(2, 5, 1, 3).setValues([[fmt_(op.at), op.by, op.at]]);
    const rs = sheet_('Rondes', R_HEAD), st = op.stats || {};
    const vals = [fmt_(op.at), op.by, st.total || 0, st.done || 0, st.green || 0, st.red || 0];
    const f = rs.getLastRow() > 1 && rs.getRange(2, 10, rs.getLastRow() - 1, 1).createTextFinder(String(op.start)).matchEntireCell(true).findNext();
    if (f) rs.getRange(f.getRow(), 4, 1, 6).setValues([vals]);
    else rs.appendRow([fmt_(op.start), cur[3], cur[1]].concat(vals, [op.start]));
    return { id: op.opId, ok: true };
  }
  if (op.t === 'undo') {
    const undo = new Set((op.ops || []).map(String));
    const n = hs.getLastRow() - 1;
    if (n < 1) return { id: op.opId, ok: true };
    const hv = hs.getRange(2, 1, n, H_HEAD.length).getValues();
    const lampsHit = new Set(), del = [];
    hv.forEach((r, i) => { if (undo.has(String(r[9]))) { del.push(i + 2); lampsHit.add(String(r[8])); } });
    if (!del.length) return { id: op.opId, ok: true };
    lampsHit.forEach(id => {
      const row = rowOf(id);
      if (!row) return;
      let last = null;
      hv.forEach(r => { if (String(r[8]) === id && !undo.has(String(r[9])) && (!last || Number(r[10]) >= Number(last[10]))) last = r; });
      ls.getRange(row, 5, 1, 6).setValues([last
        ? [String(last[3]), fmt_(last[10]), String(last[5]), String(last[6]), String(last[7]), Number(last[10])]
        : ['', '', '', '', '', 0]]);
    });
    del.sort((a, b) => b - a).forEach(r => hs.deleteRow(r));
    return { id: op.opId, ok: true };
  }
  return { id: op.opId, ok: false, error: 'onbekende actie' };
}
