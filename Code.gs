/** @OnlyCurrentDoc */
/**
 * Föhr Kalender – Speicher im Google Sheet
 * -----------------------------------------
 * Dieses Script speichert Personen und Buchungen in diesem Google Sheet
 * und stellt sie der Buchungsseite (index.html auf GitHub) zur Verfügung.
 *
 * Einrichtung: einmal die Funktion "setup" ausführen, dann als Web-App bereitstellen.
 * WICHTIG: Nach jeder Änderung an diesem Code -> Bereitstellen > Bereitstellungen verwalten
 *          > Bearbeiten (Stift) > Version: "Neue Version" > Bereitstellen.
 */

const SISTERS = ['Bettina', 'Charlotte', 'Annette', 'Luise'];
const SHEET_PEOPLE = 'Personen';
const SHEET_BOOKINGS = 'Buchungen';
const DAY_MS = 24 * 60 * 60 * 1000;

/** Einmal ausführen: legt die Tabellenblätter an. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let people = ss.getSheetByName(SHEET_PEOPLE) || ss.insertSheet(SHEET_PEOPLE);
  if (people.getLastRow() === 0) {
    people.appendRow(['Name', 'Gehört zu']);
    SISTERS.forEach(function (s) { people.appendRow([s, s]); });
    people.setFrozenRows(1);
    people.getRange('A1:B1').setFontWeight('bold');
  }

  let bookings = ss.getSheetByName(SHEET_BOOKINGS) || ss.insertSheet(SHEET_BOOKINGS);
  if (bookings.getLastRow() === 0) {
    bookings.appendRow(['ID', 'Gebucht am', 'Person', 'Schwester', 'Anreise', 'Abreise',
                        'Nächte', 'Status', 'Notiz', 'Storniert am']);
    bookings.setFrozenRows(1);
    bookings.getRange('A1:J1').setFontWeight('bold');
  }
  bookings.getRange('E:F').setNumberFormat('@'); // Datum als Text yyyy-mm-dd speichern

  // Leeres Standardblatt entfernen
  ['Tabelle1', 'Sheet1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

/** Lesen: liefert alle Personen und Buchungen. */
function doGet() {
  try {
    return out({ ok: true, data: readAll() });
  } catch (err) {
    return out({ ok: false, error: err.message });
  }
}

/** Schreiben: neue Buchung, Stornierung, neue Person. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // Wer zuerst kommt, wird zuerst gespeichert
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'addBooking') addBooking(req);
    else if (req.action === 'cancelBooking') cancelBooking(req);
    else if (req.action === 'addPerson') addPerson(req);
    else throw new Error('Unbekannte Aktion.');
    return out({ ok: true, data: readAll() });
  } catch (err) {
    return out({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------

function readAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();

  const people = sheet(SHEET_PEOPLE).getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) { return { name: String(r[0]).trim(), sister: String(r[1]).trim() }; });

  const bookings = sheet(SHEET_BOOKINGS).getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0]; })
    .map(function (r) {
      return {
        id: String(r[0]),
        bookedAt: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
        person: String(r[2]),
        sister: String(r[3]),
        arrival: dateStr(r[4], tz),
        departure: dateStr(r[5], tz),
        nights: Number(r[6]) || 0,
        status: String(r[7] || 'aktiv'),
        note: String(r[8] || '')
      };
    });

  return { sisters: SISTERS, people: people, bookings: bookings };
}

function addBooking(req) {
  const arrival = checkDate(req.arrival, 'Anreise');
  const departure = checkDate(req.departure, 'Abreise');
  const nights = Math.round((toUtc(departure) - toUtc(arrival)) / DAY_MS);
  if (nights < 1) throw new Error('Die Abreise muss nach der Anreise liegen.');
  if (nights > 366) throw new Error('Eine Buchung darf höchstens ein Jahr lang sein.');

  const person = findPerson(req.person);
  if (!person) throw new Error('Diese Person ist nicht in der Personenliste.');

  const note = String(req.note || '').trim().slice(0, 200);
  sheet(SHEET_BOOKINGS).appendRow([
    Utilities.getUuid(), new Date(), person.name, person.sister,
    arrival, departure, nights, 'aktiv', note, ''
  ]);
}

function cancelBooking(req) {
  const sh = sheet(SHEET_BOOKINGS);
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]) === String(req.id)) {
      sh.getRange(i + 1, 8).setValue('storniert');
      sh.getRange(i + 1, 10).setValue(new Date());
      return;
    }
  }
  throw new Error('Buchung nicht gefunden.');
}

function addPerson(req) {
  const name = String(req.name || '').trim();
  const sisterName = String(req.sister || '').trim();
  if (name.length < 1 || name.length > 60) throw new Error('Bitte einen Namen eingeben (max. 60 Zeichen).');
  if (SISTERS.indexOf(sisterName) === -1) throw new Error('Bitte eine der vier Schwestern auswählen.');
  if (findPerson(name)) throw new Error('"' + name + '" gibt es schon in der Liste.');
  sheet(SHEET_PEOPLE).appendRow([name, sisterName]);
}

// ---------------------------------------------------------------------------

function sheet(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Tabellenblatt "' + name + '" fehlt – bitte einmal "setup" ausführen.');
  return sh;
}

function findPerson(name) {
  const n = String(name || '').trim().toLowerCase();
  return readAll().people.filter(function (p) { return p.name.toLowerCase() === n; })[0] || null;
}

function checkDate(v, label) {
  const s = String(v || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || isNaN(toUtc(s))) throw new Error(label + ': ungültiges Datum.');
  return s;
}

function toUtc(s) {
  const p = s.split('-').map(Number);
  return Date.UTC(p[0], p[1] - 1, p[2]);
}

function dateStr(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v).trim();
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
