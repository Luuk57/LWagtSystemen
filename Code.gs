const WEBAPP_URL = "https://script.google.com/macros/s/AKfycbzX8AiBfvfHChK6Fo4qBXN0hasaMhwc63UbgPJYfOGFcVWAKAztT6BDuwR275fk8Ubvxg/exec";

const SHEET_NAMES = {
  AGENDA: 'Agenda',
  VOCHT: 'Vocht',
  VERVOER: 'Vervoer',
  INSTELLINGEN: 'Instellingen'
};

function doGet(e) {
  ensureSheetsExist();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('LW — Agenda & Modules')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function includeFile(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getTargetSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Geen actieve Google Sheet gekoppeld. Open dit script via Extensies -> Apps Script vanuit je Google Sheet.');
}

function ensureSheetsExist() {
  const ss = getTargetSpreadsheet();

  let agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  if (!agendaSheet) {
    agendaSheet = ss.insertSheet(SHEET_NAMES.AGENDA);
    agendaSheet.appendRow([
      'id',
      'serieId',
      'datum',
      'startTijd',
      'eindTijd',
      'heleDag',
      'titel',
      'categorie',
      'herhaling',
      'notitie',
      'aangemaaktOp'
    ]);
  }

  let vochtSheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  if (!vochtSheet) {
    vochtSheet = ss.insertSheet(SHEET_NAMES.VOCHT);
    vochtSheet.appendRow([
      'id',
      'datum',
      'tijd',
      'drankje',
      'hoeveelheidMl',
      'aangemaaktOp'
    ]);
  }

  let vervoerSheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  if (!vervoerSheet) {
    vervoerSheet = ss.insertSheet(SHEET_NAMES.VERVOER);
    vervoerSheet.appendRow([
      'id',
      'datum',
      'bedrijf',
      'vervoerder',
      'vanNaar',
      'startTijd',
      'tussenstops',
      'stopTijd',
      'aangemaaktOp'
    ]);
  }

  let instSheet = ss.getSheetByName(SHEET_NAMES.INSTELLINGEN);
  if (!instSheet) {
    instSheet = ss.insertSheet(SHEET_NAMES.INSTELLINGEN);
    instSheet.appendRow(['sleutel', 'waarde']);
    instSheet.appendRow(['daglimietVochtMl', 1000]);
  }
}

function getInitialData() {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nuIso = new Date().toISOString();

  // Agenda ophalen
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const agendaValues = agendaSheet.getDataRange().getValues();
  const afspraken = [];
  for (let i = 1; i < agendaValues.length; i++) {
    const r = agendaValues[i];
    if (!r[0]) continue;
    afspraken.push({
      id: String(r[0]),
      serieId: String(r[1] || ''),
      datum: formatDateStr(r[2], tz),
      startTijd: formatTimeStr(r[3], tz),
      eindTijd: formatTimeStr(r[4], tz),
      heleDag: Boolean(r[5]),
      titel: String(r[6] || ''),
      categorie: String(r[7] || 'Agenda / Algemeen'),
      herhaling: String(r[8] || 'Geen'),
      notitie: String(r[9] || '')
    });
  }

  // Vocht ophalen
  const vochtSheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  const vochtValues = vochtSheet.getDataRange().getValues();
  const vochtEntries = [];
  for (let i = 1; i < vochtValues.length; i++) {
    const r = vochtValues[i];
    if (!r[0]) continue;
    vochtEntries.push({
      id: String(r[0]),
      datum: formatDateStr(r[1], tz),
      tijd: formatTimeStr(r[2], tz),
      drankje: String(r[3] || ''),
      hoeveelheidMl: Number(r[4] || 0)
    });
  }

  // Vervoer ophalen
  const vervoerSheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const vervoerValues = vervoerSheet.getDataRange().getValues();
  const ritten = [];
  for (let i = 1; i < vervoerValues.length; i++) {
    const r = vervoerValues[i];
    if (!r[0]) continue;
    ritten.push({
      id: String(r[0]),
      datum: formatDateStr(r[1], tz),
      bedrijf: String(r[2] || ''),
      vervoerder: String(r[3] || ''),
      vanNaar: String(r[4] || ''),
      startTijd: formatTimeStr(r[5], tz),
      tussenstops: String(r[6] || ''),
      stopTijd: formatTimeStr(r[7], tz)
    });
  }

  // Limiet ophalen
  let daglimietVochtMl = 1000;
  const instSheet = ss.getSheetByName(SHEET_NAMES.INSTELLINGEN);
  const instValues = instSheet.getDataRange().getValues();
  for (let i = 1; i < instValues.length; i++) {
    if (String(instValues[i][0]) === 'daglimietVochtMl' && Number(instValues[i][1]) > 0) {
      daglimietVochtMl = Number(instValues[i][1]);
    }
  }

  return {
    webappUrl: WEBAPP_URL,
    lastUpdated: nuIso,
    vandaag: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    afspraken: afspraken,
    vochtEntries: vochtEntries,
    ritten: ritten,
    daglimietVochtMl: daglimietVochtMl
  };
}

function formatDateStr(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (!isNaN(d)) return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return s;
}

function formatTimeStr(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  const s = String(val).trim();
  if (/^\d{2}:\d{2}$/.test(s)) return s;
  return s;
}

function parseIsoDate(isoStr) {
  const parts = String(isoStr).split('-');
  return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
}

function toIsoDate(dateObj, tz) {
  return Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd');
}

function genereerHerhaalData(startIso, eindIso, herhaling, tz) {
  const startDate = parseIsoDate(startIso);
  let endDate = eindIso ? parseIsoDate(eindIso) : null;

  if (!endDate || endDate < startDate) {
    if (herhaling === 'Geen') {
      endDate = new Date(startDate.getTime());
    } else if (herhaling === 'Elke dag' || herhaling === 'Om de dag' || herhaling === 'Ma-Wo-Vrij' || herhaling === 'Di-Do-Za') {
      endDate = new Date(startDate.getFullYear(), startDate.getMonth() + 2, startDate.getDate(), 12, 0, 0);
    } else if (herhaling === 'Wekelijks') {
      endDate = new Date(startDate.getFullYear(), startDate.getMonth() + 3, startDate.getDate(), 12, 0, 0);
    } else if (herhaling === 'Maandelijks') {
      endDate = new Date(startDate.getFullYear() + 1, startDate.getMonth(), startDate.getDate(), 12, 0, 0);
    } else if (herhaling === 'Jaarlijks') {
      endDate = new Date(startDate.getFullYear() + 3, startDate.getMonth(), startDate.getDate(), 12, 0, 0);
    } else {
      endDate = new Date(startDate.getTime());
    }
  }

  const maxDate = new Date(startDate.getTime() + 730 * 24 * 60 * 60 * 1000);
  if (endDate > maxDate) endDate = maxDate;

  const datums = [];
  const dagMs = 24 * 60 * 60 * 1000;
  const cursor = new Date(startDate.getTime());

  while (cursor <= endDate) {
    const diffDagen = Math.round((cursor - startDate) / dagMs);
    const dagVanWeek = cursor.getDay();
    let past = false;

    switch (herhaling) {
      case 'Geen':
        past = (diffDagen === 0);
        break;
      case 'Elke dag':
        past = true;
        break;
      case 'Om de dag':
        past = (diffDagen % 2 === 0);
        break;
      case 'Ma-Wo-Vrij':
        past = (dagVanWeek === 1 || dagVanWeek === 3 || dagVanWeek === 5);
        break;
      case 'Di-Do-Za':
        past = (dagVanWeek === 2 || dagVanWeek === 4 || dagVanWeek === 6);
        break;
      case 'Wekelijks':
        past = (diffDagen % 7 === 0);
        break;
      case 'Maandelijks':
        past = (cursor.getDate() === startDate.getDate());
        break;
      case 'Jaarlijks':
        past = (cursor.getMonth() === startDate.getMonth() && cursor.getDate() === startDate.getDate());
        break;
      default:
        past = (diffDagen === 0);
    }

    if (past) {
      datums.push(toIsoDate(cursor, tz));
    }

    if (herhaling === 'Maandelijks') {
      const nextMonth = cursor.getMonth() + 1;
      const nextYear = cursor.getFullYear() + Math.floor(nextMonth / 12);
      const normMonth = nextMonth % 12;
      const daysInMonth = new Date(nextYear, normMonth + 1, 0).getDate();
      cursor.setFullYear(nextYear, normMonth, Math.min(startDate.getDate(), daysInMonth));
    } else if (herhaling === 'Jaarlijks') {
      cursor.setFullYear(cursor.getFullYear() + 1, startDate.getMonth(), startDate.getDate());
    } else {
      cursor.setTime(cursor.getTime() + dagMs);
    }
  }

  return datums;
}

function slaAfspraakOp(payload) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nuStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  const herhaling = payload.herhaling || 'Geen';
  const datums = genereerHerhaalData(
    payload.datum,
    payload.totDatum || '',
    herhaling,
    tz
  );

  const serieId = 'SER-' + Utilities.getUuid().slice(0, 8);
  const toegevoegd = [];

  datums.forEach((dStr, idx) => {
    const id = 'AF-' + Utilities.getUuid().slice(0, 8) + '-' + idx;
    const heleDag = Boolean(payload.heleDag);
    const startTijd = heleDag ? '' : (payload.startTijd || '09:00');
    const eindTijd = heleDag ? '' : (payload.eindTijd || '10:00');
    const titel = String(payload.titel || 'Afspraak').trim();
    const categorie = String(payload.categorie || 'Agenda / Algemeen').trim();
    const notitie = String(payload.notitie || '').trim();

    sheet.appendRow([
      id,
      serieId,
      dStr,
      startTijd,
      eindTijd,
      heleDag,
      titel,
      categorie,
      herhaling,
      notitie,
      nuStr
    ]);

    toegevoegd.push({
      id: id,
      serieId: serieId,
      datum: dStr,
      startTijd: startTijd,
      eindTijd: eindTijd,
      heleDag: heleDag,
      titel: titel,
      categorie: categorie,
      herhaling: herhaling,
      notitie: notitie
    });
  });

  SpreadsheetApp.flush();
  return {
    aantalRegels: toegevoegd.length,
    afspraken: toegevoegd
  };
}

function verwijderAfspraak(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function slaVochtOp(entry) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const id = 'VC-' + Utilities.getUuid().slice(0, 8);
  const datum = entry.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const tijd = entry.tijd || Utilities.formatDate(nu, tz, 'HH:mm');
  const drankje = String(entry.drankje || 'Water').trim();
  const hoeveelheidMl = Number(entry.hoeveelheidMl || 0);
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  sheet.appendRow([id, datum, tijd, drankje, hoeveelheidMl, aangemaaktOp]);
  SpreadsheetApp.flush();

  return {
    id: id,
    datum: datum,
    tijd: tijd,
    drankje: drankje,
    hoeveelheidMl: hoeveelheidMl
  };
}

function verwijderVocht(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function slaRitOp(rit) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const id = 'RT-' + Utilities.getUuid().slice(0, 8);
  const datum = rit.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const row = {
    id: id,
    datum: datum,
    bedrijf: String(rit.bedrijf || 'Prive').trim(),
    vervoerder: String(rit.vervoerder || 'Luuk').trim(),
    vanNaar: String(rit.vanNaar || '').trim(),
    startTijd: String(rit.startTijd || '').trim(),
    tussenstops: String(rit.tussenstops || '').trim(),
    stopTijd: String(rit.stopTijd || '').trim()
  };

  sheet.appendRow([
    row.id,
    row.datum,
    row.bedrijf,
    row.vervoerder,
    row.vanNaar,
    row.startTijd,
    row.tussenstops,
    row.stopTijd,
    aangemaaktOp
  ]);
  SpreadsheetApp.flush();

  return row;
}
