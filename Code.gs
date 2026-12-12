/**
 * L. Wagt Systems - Persoonlijk Dashboard Backend (Code.gs)
 * Ondersteunt zowel nieuwe als bestaande kolomnamen (bijv. Datum/date, Drankje/naam, Hoeveelheid/ml)
 */

const SHEET_CONFIG = {
  Instellingen: ['Sleutel', 'Waarde'],
  Categorieen: ['id', 'name', 'color', 'visible', 'locked'],
  Agenda: ['id', 'seriesId', 'title', 'date', 'allDay', 'startTime', 'endTime', 'repeat', 'categoryId', 'notes'],
  Vocht: ['id', 'date', 'time', 'naam', 'ml'],
  Voeding: ['id', 'date', 'time', 'text', 'gewicht'],
  Vervoer: ['id', 'date', 'time', 'type', 'bedrijf', 'vervoerder', 'route', 'startTime', 'stopTime', 'tussenstopsJson'],
  Dialyse: ['id', 'date', 'time', 'sys', 'dia', 'pulse', 'note'],
  Medicatie: ['id', 'naam', 'tijd', 'ingenomenDatum'],
  Archief: ['id', 'date', 'title', 'body'],
  Geluid: ['id', 'date', 'time', 'naam', 'driveUrl']
};

function ensureSheetsExist_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_CONFIG).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      const headers = SHEET_CONFIG[sheetName];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e8f0fe');
      sheet.setFrozenRows(1);
    }
  });
  return ss;
}

/**
 * Hulpfunctie: haalt een waarde op uit een rij-object ongeacht hoofdletters of Nederlandse/Engelse kolomnaam.
 */
function pickField_(obj, candidates, fallback = '') {
  const keys = Object.keys(obj);
  for (let i = 0; i < candidates.length; i++) {
    const target = candidates[i].toLowerCase();
    const foundKey = keys.find(k => k.toLowerCase() === target);
    if (foundKey !== undefined && obj[foundKey] !== '' && obj[foundKey] !== null && obj[foundKey] !== undefined) {
      return obj[foundKey];
    }
  }
  return fallback;
}

function doGet(e) {
  try {
    const ss = ensureSheetsExist_();

    // 1. Instellingen
    const settingsSheet = ss.getSheetByName('Instellingen');
    const settings = {};
    const sLast = settingsSheet.getLastRow();
    if (sLast >= 2) {
      const sRows = settingsSheet.getRange(2, 1, sLast - 1, 2).getValues();
      sRows.forEach(r => {
        const key = String(r[0] || '').trim();
        if (key) settings[key] = r[1];
      });
    }

    // 2. Categorieën
    const categories = readObjectsFromSheet_(ss.getSheetByName('Categorieen'), SHEET_CONFIG.Categorieen).map(c => ({
      id: String(pickField_(c, ['id'], '')),
      name: String(pickField_(c, ['name', 'naam'], '')),
      color: String(pickField_(c, ['color', 'kleur'], '#1a73e8')),
      visible: String(pickField_(c, ['visible', 'zichtbaar'], 'true')).toLowerCase() === 'true',
      locked: String(pickField_(c, ['locked', 'vergrendeld'], 'false')).toLowerCase() === 'true'
    }));

    // 3. Agenda (elke dag staat als losse rij in de Sheet, gekoppeld via seriesId)
    const events = readObjectsFromSheet_(ss.getSheetByName('Agenda'), SHEET_CONFIG.Agenda).map((ev, idx) => ({
      id: String(pickField_(ev, ['id'], 'ev_' + idx)),
      seriesId: String(pickField_(ev, ['seriesId', 'reeksId'], '')),
      title: String(pickField_(ev, ['title', 'titel'], '')),
      date: formatDateStr_(pickField_(ev, ['date', 'datum'], '')),
      allDay: String(pickField_(ev, ['allDay', 'heledag'], 'false')).toLowerCase() === 'true',
      startTime: formatTimeStr_(pickField_(ev, ['startTime', 'begintijd'], '')),
      endTime: formatTimeStr_(pickField_(ev, ['endTime', 'eindtijd'], '')),
      repeat: String(pickField_(ev, ['repeat', 'herhaling'], 'geen')),
      categoryId: String(pickField_(ev, ['categoryId', 'categorie'], 'cat_agenda')),
      notes: String(pickField_(ev, ['notes', 'notitie'], ''))
    }));

    // 4. Vocht (ondersteunt zowel id/date/time/naam/ml als Datum/Tijd/Drankje/Hoeveelheid/Aantal)
    const vocht = readObjectsFromSheet_(ss.getSheetByName('Vocht'), SHEET_CONFIG.Vocht).map((v, idx) => {
      const rawId = pickField_(v, ['id'], '');
      const rawDate = pickField_(v, ['date', 'datum'], '');
      const rawTime = pickField_(v, ['time', 'tijd'], '');
      const rawNaam = pickField_(v, ['naam', 'drankje', 'drank', 'soort', 'name', 'omschrijving'], 'Drankje');
      const rawMl = pickField_(v, ['ml', 'hoeveelheid', 'aantal', 'volume'], 0);
      const numericMl = Number(String(rawMl).replace(/[^\d.-]/g, '')) || 0;

      return {
        id: Number(rawId) || (Date.now() + idx),
        date: formatDateStr_(rawDate),
        time: formatTimeStr_(rawTime),
        naam: String(rawNaam || 'Drankje'),
        ml: numericMl
      };
    }).filter(v => v.date !== '' || v.ml > 0);

    // 5. Voeding
    const voeding = readObjectsFromSheet_(ss.getSheetByName('Voeding'), SHEET_CONFIG.Voeding).map((v, idx) => ({
      id: Number(pickField_(v, ['id'], '')) || (Date.now() + idx),
      date: formatDateStr_(pickField_(v, ['date', 'datum'], '')),
      time: formatTimeStr_(pickField_(v, ['time', 'tijd'], '')),
      text: String(pickField_(v, ['text', 'maaltijd', 'eten', 'omschrijving'], '')),
      gewicht: String(pickField_(v, ['gewicht', 'weight'], ''))
    }));

    // 6. Vervoer
    const vervoer = readObjectsFromSheet_(ss.getSheetByName('Vervoer'), SHEET_CONFIG.Vervoer).map((r, idx) => {
      let tussenstops = [];
      const tsRaw = pickField_(r, ['tussenstopsJson', 'tussenstops'], '');
      if (tsRaw) {
        try {
          const parsed = JSON.parse(String(tsRaw));
          if (Array.isArray(parsed)) tussenstops = parsed;
        } catch (err) {}
      }
      const bedrijf = String(pickField_(r, ['bedrijf', 'type'], 'Prive'));
      return {
        id: Number(pickField_(r, ['id'], '')) || (Date.now() + idx),
        date: formatDateStr_(pickField_(r, ['date', 'datum'], '')),
        time: formatTimeStr_(pickField_(r, ['time', 'startTime', 'tijd'], '')),
        type: bedrijf,
        bedrijf: bedrijf,
        vervoerder: String(pickField_(r, ['vervoerder', 'chauffeur'], '')),
        route: String(pickField_(r, ['route', 'traject'], '')),
        startTime: formatTimeStr_(pickField_(r, ['startTime', 'time', 'starttijd'], '')),
        stopTime: formatTimeStr_(pickField_(r, ['stopTime', 'stoptijd'], '')),
        tussenstops: tussenstops
      };
    });

    // 7. Dialyse
    const dialyse = readObjectsFromSheet_(ss.getSheetByName('Dialyse'), SHEET_CONFIG.Dialyse).map((m, idx) => ({
      id: Number(pickField_(m, ['id'], '')) || (Date.now() + idx),
      date: formatDateStr_(pickField_(m, ['date', 'datum'], '')),
      time: formatTimeStr_(pickField_(m, ['time', 'tijd'], '')),
      sys: String(pickField_(m, ['sys', 'bovendruk'], '')),
      dia: String(pickField_(m, ['dia', 'onderdruk'], '')),
      pulse: String(pickField_(m, ['pulse', 'hartslag', 'pols'], '')),
      note: String(pickField_(m, ['note', 'notitie'], ''))
    }));

    // 8. Medicatie
    const medicatie = readObjectsFromSheet_(ss.getSheetByName('Medicatie'), SHEET_CONFIG.Medicatie).map((m, idx) => ({
      id: Number(pickField_(m, ['id'], '')) || (Date.now() + idx),
      naam: String(pickField_(m, ['naam', 'medicijn'], '')),
      tijd: formatTimeStr_(pickField_(m, ['tijd', 'time'], '')),
      ingenomenDatum: formatDateStr_(pickField_(m, ['ingenomenDatum', 'datum'], ''))
    }));

    // 9. Archief
    const archief = readObjectsFromSheet_(ss.getSheetByName('Archief'), SHEET_CONFIG.Archief).map((a, idx) => ({
      id: Number(pickField_(a, ['id'], '')) || (Date.now() + idx),
      date: formatDateStr_(pickField_(a, ['date', 'datum'], '')),
      title: String(pickField_(a, ['title', 'titel'], '')),
      body: String(pickField_(a, ['body', 'inhoud'], ''))
    }));

    // 10. Geluid
    const geluid = readObjectsFromSheet_(ss.getSheetByName('Geluid'), SHEET_CONFIG.Geluid).map((g, idx) => ({
      id: Number(pickField_(g, ['id'], '')) || (Date.now() + idx),
      date: formatDateStr_(pickField_(g, ['date', 'datum'], '')),
      time: formatTimeStr_(pickField_(g, ['time', 'tijd'], '')),
      naam: String(pickField_(g, ['naam', 'bestandsnaam'], '')),
      driveUrl: String(pickField_(g, ['driveUrl', 'url', 'link'], ''))
    }));

    return jsonResponse_({
      status: 'ok',
      data: {
        settings,
        categories,
        events,
        vocht,
        voeding,
        vervoer,
        dialyse,
        medicatie,
        archief,
        geluid
      }
    });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = ensureSheetsExist_();
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action || '';

    if (action === 'saveSettings') {
      const incomingSettings = body.settings || {};
      upsertSettings_(ss.getSheetByName('Instellingen'), incomingSettings);
      return jsonResponse_({ status: 'ok', message: 'Instellingen veilig opgeslagen' });
    }

    if (action === 'syncAll') {
      const d = body.data || {};

      if (d.settings && typeof d.settings === 'object') {
        upsertSettings_(ss.getSheetByName('Instellingen'), d.settings);
      }
      if (Array.isArray(d.categories) && d.categories.length > 0) {
        writeObjectsToSheet_(ss.getSheetByName('Categorieen'), SHEET_CONFIG.Categorieen, d.categories, true);
      }
      if (Array.isArray(d.events)) {
        const mappedEvents = d.events.map(ev => ({
          id: ev.id || '',
          seriesId: ev.seriesId || '',
          title: ev.title || '',
          date: ev.date || '',
          allDay: !!ev.allDay,
          startTime: formatTimeStr_(ev.startTime || ''),
          endTime: formatTimeStr_(ev.endTime || ''),
          repeat: ev.repeat || 'geen',
          categoryId: ev.categoryId || 'cat_agenda',
          notes: ev.notes || ''
        }));
        writeObjectsToSheet_(ss.getSheetByName('Agenda'), SHEET_CONFIG.Agenda, mappedEvents, false);
      }
      if (Array.isArray(d.vocht)) {
        writeObjectsToSheet_(ss.getSheetByName('Vocht'), SHEET_CONFIG.Vocht, d.vocht, false);
      }
      if (Array.isArray(d.voeding)) {
        writeObjectsToSheet_(ss.getSheetByName('Voeding'), SHEET_CONFIG.Voeding, d.voeding, false);
      }
      if (Array.isArray(d.vervoer)) {
        const mappedVervoer = d.vervoer.map(r => ({
          id: r.id || Date.now(),
          date: r.date || '',
          time: r.startTime || r.time || '',
          type: r.bedrijf || r.type || 'Prive',
          bedrijf: r.bedrijf || r.type || 'Prive',
          vervoerder: r.vervoerder || '',
          route: r.route || '',
          startTime: r.startTime || r.time || '',
          stopTime: r.stopTime || '',
          tussenstopsJson: JSON.stringify(Array.isArray(r.tussenstops) ? r.tussenstops : [])
        }));
        writeObjectsToSheet_(ss.getSheetByName('Vervoer'), SHEET_CONFIG.Vervoer, mappedVervoer, false);
      }
      if (Array.isArray(d.dialyse)) {
        writeObjectsToSheet_(ss.getSheetByName('Dialyse'), SHEET_CONFIG.Dialyse, d.dialyse, false);
      }
      if (Array.isArray(d.medicatie) && d.medicatie.length > 0) {
        writeObjectsToSheet_(ss.getSheetByName('Medicatie'), SHEET_CONFIG.Medicatie, d.medicatie, false);
      }
      if (Array.isArray(d.archief)) {
        writeObjectsToSheet_(ss.getSheetByName('Archief'), SHEET_CONFIG.Archief, d.archief, false);
      }
      if (Array.isArray(d.geluid)) {
        writeObjectsToSheet_(ss.getSheetByName('Geluid'), SHEET_CONFIG.Geluid, d.geluid, false);
      }

      const evCount = Array.isArray(d.events) ? d.events.length : 0;
      return jsonResponse_({ status: 'ok', message: 'Gegevens gesynchroniseerd (' + evCount + ' agendaregels)', eventsCount: evCount });
    }

    if (action === 'uploadAudio') {
      const fileName = body.fileName || ('Opname_' + Date.now() + '.webm');
      const mimeType = body.mimeType || 'audio/webm';
      const base64 = body.base64 || '';
      if (!base64) {
        return jsonResponse_({ status: 'error', message: 'Geen audiogegevens ontvangen' });
      }
      const folderName = 'LWagt_Audio';
      const folders = DriveApp.getFoldersByName(folderName);
      const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
      const bytes = Utilities.base64Decode(base64);
      const blob = Utilities.newBlob(bytes, mimeType, fileName);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

      return jsonResponse_({
        status: 'ok',
        fileUrl: file.getUrl(),
        fileId: file.getId()
      });
    }

    return jsonResponse_({ status: 'error', message: 'Onbekende actie: ' + action });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function upsertSettings_(sheet, newSettings) {
  const existingMap = {};
  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    rows.forEach(r => {
      const k = String(r[0] || '').trim();
      if (k) existingMap[k] = r[1];
    });
  }

  Object.keys(newSettings).forEach(key => {
    const val = newSettings[key];
    if (key === 'scriptUrl' && !val && existingMap[key]) return;
    existingMap[key] = val !== undefined && val !== null ? String(val) : '';
  });

  const keys = Object.keys(existingMap);
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 2).clearContent();
  }
  if (keys.length > 0) {
    const output = keys.map(k => [k, existingMap[k]]);
    sheet.getRange(2, 1, output.length, 2).setValues(output);
  }
}

function writeObjectsToSheet_(sheet, headers, items, allowClear) {
  const lastRow = sheet.getLastRow();

  if (!items || items.length === 0) {
    if (allowClear && lastRow >= 2) {
      sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), headers.length)).clearContent();
    }
    return;
  }

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const timeCols = ['time', 'startTime', 'endTime', 'stopTime', 'tijd'];
  const dateCols = ['date', 'datum'];
  const rows = items.map(obj => headers.map(h => {
    const val = obj[h];
    if (val === undefined || val === null) return '';
    if (timeCols.indexOf(h) > -1 && String(val).trim() !== '') {
      return "'" + formatTimeStr_(val);
    }
    if (dateCols.indexOf(h) > -1 && String(val).trim() !== '') {
      const cleanD = formatDateStr_(val);
      const m = cleanD.match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (m) {
        return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
      }
      return cleanD;
    }
    return val;
  }));

  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), headers.length)).clearContent();
  }
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function readObjectsFromSheet_(sheet, fallbackHeaders) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const lastCol = Math.max(sheet.getLastColumn(), fallbackHeaders.length);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map((h, idx) => {
    const clean = String(h || '').trim();
    return clean || fallbackHeaders[idx] || ('col_' + idx);
  });

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  return values
    .filter(row => row.some(cell => cell !== '' && cell !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        obj[h] = row[i];
      });
      return obj;
    });
}

function formatDateStr_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (dmy) {
    return dmy[3] + '-' + ('0' + dmy[2]).slice(-2) + '-' + ('0' + dmy[1]).slice(-2);
  }
  const ymd = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (ymd) {
    return ymd[1] + '-' + ('0' + ymd[2]).slice(-2) + '-' + ('0' + ymd[3]).slice(-2);
  }
  return s;
}

function formatTimeStr_(val) {
  if (val === '' || val === null || val === undefined) return '';
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  if (typeof val === 'number' && !isNaN(val)) {
    const totalMinutes = Math.round((val % 1) * 24 * 60);
    const hh = String(Math.floor(totalMinutes / 60) % 24).padStart(2, '0');
    const mm = String(totalMinutes % 60).padStart(2, '0');
    return hh + ':' + mm;
  }
  const s = String(val).trim();
  const match = s.match(/(\d{1,2}):(\d{2})/);
  if (match) {
    return ('0' + match[1]).slice(-2) + ':' + match[2];
  }
  return s;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
