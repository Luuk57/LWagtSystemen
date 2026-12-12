const SHEET_NAMES = {
  AGENDA: 'Agenda',
  VOCHT: 'Vocht',
  VOEDING: 'Voeding',
  VOEDING_OPTIES: 'VoedingOpties',
  VERVOER: 'Vervoer',
  VERVOER_OPTIES: 'VervoerOpties',
  INSTELLINGEN: 'Instellingen'
};

function doGet(e) {
  return handleApiRequest('getInitialData', {});
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || 'getInitialData';
    const data = body.payload || {};
    return handleApiRequest(action, data);
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function handleApiRequest(action, payload) {
  try {
    ensureSheetsExist();
    let result;

    switch (action) {
      case 'getInitialData':
        result = getInitialData();
        break;
      case 'slaAfspraakOp':
        result = slaAfspraakOp(payload);
        break;
      case 'bewerkAfspraakReeks':
        result = bewerkAfspraakReeks(payload);
        break;
      case 'verwijderAfspraakReeks':
        result = verwijderAfspraakReeks(payload);
        break;
      case 'slaVochtOp':
        result = slaVochtOp(payload);
        break;
      case 'verwijderVocht':
        result = verwijderVocht(payload.id);
        break;
      case 'slaVoedingOp':
        result = slaVoedingOp(payload);
        break;
      case 'bewerkVoeding':
        result = bewerkVoeding(payload);
        break;
      case 'verwijderVoeding':
        result = verwijderVoeding(payload.id);
        break;
      case 'slaRitOp':
        result = slaRitOp(payload);
        break;
      case 'verwijderRit':
        result = verwijderRit(payload.id);
        break;
      case 'bewerkRit':
        result = bewerkRit(payload);
        break;
      case 'verwijderRitReeks':
        result = verwijderRitReeks(payload);
        break;
      default:
        throw new Error('Onbekende actie: ' + action);
    }

    return jsonResponse({ ok: true, data: result });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getTargetSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) return SpreadsheetApp.openById(savedId);
  throw new Error('Geen actieve Google Sheet gekoppeld.');
}

function ensureSheetsExist() {
  const ss = getTargetSpreadsheet();

  let agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  if (!agendaSheet) {
    agendaSheet = ss.insertSheet(SHEET_NAMES.AGENDA);
    agendaSheet.appendRow([
      'id', 'serieId', 'datum', 'startTijd', 'eindTijd',
      'heleDag', 'titel', 'categorie', 'herhaling', 'notitie', 'aangemaaktOp'
    ]);
  }

  let vochtSheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  if (!vochtSheet) {
    vochtSheet = ss.insertSheet(SHEET_NAMES.VOCHT);
    vochtSheet.appendRow(['id', 'datum', 'tijd', 'drankje', 'hoeveelheidMl', 'aangemaaktOp']);
  }

  let voedingSheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  if (!voedingSheet) {
    voedingSheet = ss.insertSheet(SHEET_NAMES.VOEDING);
    voedingSheet.appendRow([
      'id', 'datum', 'tijd', 'maaltijd', 'product',
      'hoeveelheid', 'kaliumMg', 'fosfaatMg', 'natriumMg', 'eiwitG', 'notitie', 'aangemaaktOp'
    ]);
  }

  let voedingOptiesSheet = ss.getSheetByName(SHEET_NAMES.VOEDING_OPTIES);
  if (!voedingOptiesSheet) {
    voedingOptiesSheet = ss.insertSheet(SHEET_NAMES.VOEDING_OPTIES);
    voedingOptiesSheet.appendRow(['maaltijd', 'product', 'hoeveelheid', 'kaliumMg', 'fosfaatMg', 'natriumMg', 'eiwitG']);
    const defaults = [
      ['Ontbijt', '2 Boterhammen met kaas', '1 portie', 180, 190, 420, 14],
      ['Ontbijt', 'Beschuit met jam', '2 stuks', 60, 25, 95, 2],
      ['Lunch', '2 Boterhammen met kipfilet', '1 portie', 210, 140, 380, 16],
      ['Lunch', 'Kop soep (klein)', '150 ml', 190, 45, 520, 4],
      ['Diner', 'Aardappelen, groente & vlees', '1 bord', 680, 240, 350, 26],
      ['Diner', 'Pasta / Rijst met kip & groente', '1 bord', 420, 210, 310, 24],
      ['Tussendoor', 'Appel / Peer', '1 stuk', 160, 18, 2, 0.5],
      ['Tussendoor', 'Schaaltje kwark / yoghurt', '150 g', 210, 150, 65, 13]
    ];
    defaults.forEach(r => voedingOptiesSheet.appendRow(r));
  }

  let vervoerSheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const gewensteKoppen = [
    'id', 'serieId', 'datum', 'bedrijf', 'vervoerder', 'vanNaar',
    'afspraakTijd', 'startTijd', 'stopTijd', 'tussenstops', 'kenteken',
    'herhaling', 'eindDatumHerhaling', 'aangemaaktOp'
  ];
  if (!vervoerSheet) {
    vervoerSheet = ss.insertSheet(SHEET_NAMES.VERVOER);
    vervoerSheet.appendRow(gewensteKoppen);
  } else {
    const lastCol = vervoerSheet.getLastColumn();
    if (lastCol === 0) {
      vervoerSheet.appendRow(gewensteKoppen);
    } else {
      const huidigeKoppen = vervoerSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
      gewensteKoppen.forEach(kop => {
        if (huidigeKoppen.indexOf(kop) === -1) {
          const nieuweCol = vervoerSheet.getLastColumn() + 1;
          vervoerSheet.getRange(1, nieuweCol).setValue(kop);
          huidigeKoppen.push(kop);
        }
      });
    }
  }

  let optiesSheet = ss.getSheetByName(SHEET_NAMES.VERVOER_OPTIES);
  if (!optiesSheet) {
    optiesSheet = ss.insertSheet(SHEET_NAMES.VERVOER_OPTIES);
    optiesSheet.appendRow(['type', 'waarde']);
    const defaults = [
      ['vervoerstype', 'Prive'],
      ['vervoerstype', 'Comtax'],
      ['vervoerstype', 'Bluecab'],
      ['vervoerder', 'Luuk'],
      ['vervoerder', 'Jenny'],
      ['vervoerder', 'Taxi Chauffeur'],
      ['route', 'Stadskanaal -> Emmen'],
      ['route', 'Emmen -> Stadskanaal'],
      ['route', 'Stadskanaal -> Ziekenhuis'],
      ['route', 'Ziekenhuis -> Stadskanaal']
    ];
    defaults.forEach(row => optiesSheet.appendRow(row));
  }

  let instSheet = ss.getSheetByName(SHEET_NAMES.INSTELLINGEN);
  if (!instSheet) {
    instSheet = ss.insertSheet(SHEET_NAMES.INSTELLINGEN);
    instSheet.appendRow(['sleutel', 'waarde']);
    instSheet.appendRow(['daglimietVochtMl', 1000]);
  }
}

function leerVervoerOptie(ss, type, waarde) {
  const clean = String(waarde || '').trim();
  if (!clean) return;
  const sheet = ss.getSheetByName(SHEET_NAMES.VERVOER_OPTIES);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === type && String(rows[i][1]).trim().toLowerCase() === clean.toLowerCase()) {
      return;
    }
  }
  sheet.appendRow([type, clean]);
}

function getInitialData() {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';

  const agendaValues = ss.getSheetByName(SHEET_NAMES.AGENDA).getDataRange().getValues();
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

  const vochtValues = ss.getSheetByName(SHEET_NAMES.VOCHT).getDataRange().getValues();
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

  const vervoerSheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const vervoerValues = vervoerSheet.getDataRange().getValues();
  const vHeaders = vervoerValues[0].map(String);
  const idxSerie = vHeaders.indexOf('serieId');
  const idxDatum = vHeaders.indexOf('datum');
  const idxBedrijf = vHeaders.indexOf('bedrijf');
  const idxVervoerder = vHeaders.indexOf('vervoerder');
  const idxVanNaar = vHeaders.indexOf('vanNaar');
  const idxAfspraakTijd = vHeaders.indexOf('afspraakTijd');
  const idxStartTijd = vHeaders.indexOf('startTijd');
  const idxStopTijd = vHeaders.indexOf('stopTijd');
  const idxTussenstops = vHeaders.indexOf('tussenstops');
  const idxKenteken = vHeaders.indexOf('kenteken');
  const idxHerhaling = vHeaders.indexOf('herhaling');
  const idxEindDatum = vHeaders.indexOf('eindDatumHerhaling');

  const ritten = [];
  for (let i = 1; i < vervoerValues.length; i++) {
    const r = vervoerValues[i];
    if (!r[0]) continue;
    ritten.push({
      id: String(r[0]),
      serieId: idxSerie >= 0 ? String(r[idxSerie] || '') : '',
      datum: formatDateStr(idxDatum >= 0 ? r[idxDatum] : r[1], tz),
      bedrijf: String((idxBedrijf >= 0 ? r[idxBedrijf] : r[2]) || ''),
      vervoerder: String((idxVervoerder >= 0 ? r[idxVervoerder] : r[3]) || ''),
      vanNaar: String((idxVanNaar >= 0 ? r[idxVanNaar] : r[4]) || ''),
      afspraakTijd: formatTimeStr(idxAfspraakTijd >= 0 ? r[idxAfspraakTijd] : '', tz),
      startTijd: formatTimeStr(idxStartTijd >= 0 ? r[idxStartTijd] : r[5], tz),
      stopTijd: formatTimeStr(idxStopTijd >= 0 ? r[idxStopTijd] : r[7], tz),
      tussenstops: String((idxTussenstops >= 0 ? r[idxTussenstops] : r[6]) || ''),
      kenteken: String((idxKenteken >= 0 ? r[idxKenteken] : r[8]) || ''),
      herhaling: idxHerhaling >= 0 ? String(r[idxHerhaling] || 'Geen') : 'Geen',
      eindDatumHerhaling: idxEindDatum >= 0 ? formatDateStr(r[idxEindDatum], tz) : ''
    });
  }

  const optValues = ss.getSheetByName(SHEET_NAMES.VERVOER_OPTIES).getDataRange().getValues();
  const sets = {
    vervoerstype: new Set(['Prive', 'Comtax', 'Bluecab']),
    vervoerder: new Set(['Luuk', 'Jenny', 'Taxi Chauffeur']),
    route: new Set([
      'Stadskanaal -> Emmen',
      'Emmen -> Stadskanaal',
      'Stadskanaal -> Ziekenhuis',
      'Ziekenhuis -> Stadskanaal'
    ])
  };

  for (let i = 1; i < optValues.length; i++) {
    const t = String(optValues[i][0] || '').trim();
    const w = String(optValues[i][1] || '').trim();
    if (sets[t] && w) sets[t].add(w);
  }
  ritten.forEach(rit => {
    if (rit.bedrijf) sets.vervoerstype.add(rit.bedrijf);
    if (rit.vervoerder) sets.vervoerder.add(rit.vervoerder);
    if (rit.vanNaar) sets.route.add(rit.vanNaar);
  });

  let daglimietVochtMl = 1000;
  const instValues = ss.getSheetByName(SHEET_NAMES.INSTELLINGEN).getDataRange().getValues();
  for (let i = 1; i < instValues.length; i++) {
    if (String(instValues[i][0]) === 'daglimietVochtMl' && Number(instValues[i][1]) > 0) {
      daglimietVochtMl = Number(instValues[i][1]);
    }
  }

  const voedingValues = ss.getSheetByName(SHEET_NAMES.VOEDING).getDataRange().getValues();
  const voedingEntries = [];
  for (let i = 1; i < voedingValues.length; i++) {
    const r = voedingValues[i];
    if (!r[0]) continue;
    voedingEntries.push({
      id: String(r[0]),
      datum: formatDateStr(r[1], tz),
      tijd: formatTimeStr(r[2], tz),
      maaltijd: String(r[3] || 'Overig'),
      product: String(r[4] || ''),
      hoeveelheid: String(r[5] || ''),
      kaliumMg: Number(r[6] || 0),
      fosfaatMg: Number(r[7] || 0),
      natriumMg: Number(r[8] || 0),
      eiwitG: Number(r[9] || 0),
      notitie: String(r[10] || '')
    });
  }

  const vOptValues = ss.getSheetByName(SHEET_NAMES.VOEDING_OPTIES).getDataRange().getValues();
  const voedingOpties = [];
  const productSet = new Set();
  for (let i = 1; i < vOptValues.length; i++) {
    const r = vOptValues[i];
    const prod = String(r[1] || '').trim();
    if (!prod) continue;
    productSet.add(prod.toLowerCase());
    voedingOpties.push({
      maaltijd: String(r[0] || 'Overig').trim(),
      product: prod,
      hoeveelheid: String(r[2] || '').trim(),
      kaliumMg: Number(r[3] || 0),
      fosfaatMg: Number(r[4] || 0),
      natriumMg: Number(r[5] || 0),
      eiwitG: Number(r[6] || 0)
    });
  }
  voedingEntries.forEach(item => {
    if (item.product && !productSet.has(item.product.toLowerCase())) {
      productSet.add(item.product.toLowerCase());
      voedingOpties.push({
        maaltijd: item.maaltijd || 'Overig',
        product: item.product,
        hoeveelheid: item.hoeveelheid || '',
        kaliumMg: Number(item.kaliumMg || 0),
        fosfaatMg: Number(item.fosfaatMg || 0),
        natriumMg: Number(item.natriumMg || 0),
        eiwitG: Number(item.eiwitG || 0)
      });
    }
  });

  return {
    vandaag: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    afspraken: afspraken,
    vochtEntries: vochtEntries,
    voedingEntries: voedingEntries,
    voedingOpties: voedingOpties,
    ritten: ritten,
    vervoerOpties: {
      vervoerstypen: Array.from(sets.vervoerstype),
      vervoerders: Array.from(sets.vervoerder),
      routes: Array.from(sets.route)
    },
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
  return String(val).trim();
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
    if (herhaling === 'Geen') endDate = new Date(startDate.getTime());
    else if (herhaling === 'Wekelijks') endDate = new Date(startDate.getFullYear(), startDate.getMonth() + 3, startDate.getDate(), 12, 0, 0);
    else if (herhaling === 'Maandelijks') endDate = new Date(startDate.getFullYear() + 1, startDate.getMonth(), startDate.getDate(), 12, 0, 0);
    else if (herhaling === 'Jaarlijks') endDate = new Date(startDate.getFullYear() + 3, startDate.getMonth(), startDate.getDate(), 12, 0, 0);
    else endDate = new Date(startDate.getFullYear(), startDate.getMonth() + 2, startDate.getDate(), 12, 0, 0);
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
      case 'Geen': past = (diffDagen === 0); break;
      case 'Elke dag': past = true; break;
      case 'Om de dag': past = (diffDagen % 2 === 0); break;
      case 'Ma-Wo-Vrij': past = (dagVanWeek === 1 || dagVanWeek === 3 || dagVanWeek === 5); break;
      case 'Di-Do-Za': past = (dagVanWeek === 2 || dagVanWeek === 4 || dagVanWeek === 6); break;
      case 'Wekelijks': past = (diffDagen % 7 === 0); break;
      case 'Maandelijks': past = (cursor.getDate() === startDate.getDate()); break;
      case 'Jaarlijks': past = (cursor.getMonth() === startDate.getMonth() && cursor.getDate() === startDate.getDate()); break;
      default: past = (diffDagen === 0);
    }

    if (past) datums.push(toIsoDate(cursor, tz));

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
  const sheet = getTargetSpreadsheet().getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nuStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  const herhaling = payload.herhaling || 'Geen';
  const datums = genereerHerhaalData(payload.datum, payload.totDatum || '', herhaling, tz);
  const serieId = 'SER-' + Utilities.getUuid().slice(0, 8);

  datums.forEach((dStr, idx) => {
    const id = 'AF-' + Utilities.getUuid().slice(0, 8) + '-' + idx;
    const heleDag = Boolean(payload.heleDag);
    sheet.appendRow([
      id,
      serieId,
      dStr,
      heleDag ? '' : (payload.startTijd || '09:00'),
      heleDag ? '' : (payload.eindTijd || '10:00'),
      heleDag,
      String(payload.titel || 'Afspraak').trim(),
      String(payload.categorie || 'Agenda / Algemeen').trim(),
      herhaling,
      String(payload.notitie || '').trim(),
      nuStr
    ]);
  });

  SpreadsheetApp.flush();
  return { aantalRegels: datums.length };
}

function bewerkAfspraakReeks(payload) {
  ensureSheetsExist();
  const sheet = getTargetSpreadsheet().getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const values = sheet.getDataRange().getValues();
  const bereik = payload.bereik || 'deze';
  const targetId = String(payload.id || '');
  const targetSerieId = String(payload.serieId || '');
  const refDatum = String(payload.oorspronkelijkeDatum || payload.datum || '');

  const heleDag = Boolean(payload.heleDag);
  const startTijd = heleDag ? '' : (payload.startTijd || '09:00');
  const eindTijd = heleDag ? '' : (payload.eindTijd || '10:00');
  const titel = String(payload.titel || 'Afspraak').trim();
  const categorie = String(payload.categorie || 'Agenda / Algemeen').trim();
  const notitie = String(payload.notitie || '').trim();

  let bijgewerkt = 0;
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    const rowId = String(r[0]);
    const rowSerieId = String(r[1] || '');
    const rowDatum = formatDateStr(r[2], tz);

    const match =
      (bereik === 'deze' && rowId === targetId) ||
      (bereik === 'volgende' && ((targetSerieId && rowSerieId === targetSerieId && rowDatum >= refDatum) || rowId === targetId)) ||
      (bereik === 'alle' && ((targetSerieId && rowSerieId === targetSerieId) || rowId === targetId));

    if (match) {
      const nieuweDatum = (bereik === 'deze' && payload.datum) ? payload.datum : rowDatum;
      sheet.getRange(i + 1, 3, 1, 8).setValues([[
        nieuweDatum, startTijd, eindTijd, heleDag, titel, categorie, String(r[8] || 'Geen'), notitie
      ]]);
      bijgewerkt++;
    }
  }

  SpreadsheetApp.flush();
  return { aantalBijgewerkt: bijgewerkt };
}

function verwijderAfspraakReeks(payload) {
  const sheet = getTargetSpreadsheet().getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const values = sheet.getDataRange().getValues();
  const bereik = payload.bereik || 'deze';
  const targetId = String(payload.id || '');
  const targetSerieId = String(payload.serieId || '');
  const refDatum = String(payload.datum || '');

  const rijen = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    const rowId = String(r[0]);
    const rowSerieId = String(r[1] || '');
    const rowDatum = formatDateStr(r[2], tz);

    const match =
      (bereik === 'deze' && rowId === targetId) ||
      (bereik === 'volgende' && ((targetSerieId && rowSerieId === targetSerieId && rowDatum >= refDatum) || rowId === targetId)) ||
      (bereik === 'alle' && ((targetSerieId && rowSerieId === targetSerieId) || rowId === targetId));

    if (match) rijen.push(i + 1);
  }

  for (let j = rijen.length - 1; j >= 0; j--) {
    sheet.deleteRow(rijen[j]);
  }

  SpreadsheetApp.flush();
  return { aantalVerwijderd: rijen.length };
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
  upsertVochtAgendaDag(ss, datum, tz, aangemaaktOp);

  SpreadsheetApp.flush();
  return { id, datum, tijd, drankje, hoeveelheidMl };
}

function upsertVochtAgendaDag(ss, datum, tz, nuStr) {
  const vochtSheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  const vochtRows = vochtSheet.getDataRange().getValues();
  let dagTotaal = 0;
  for (let i = 1; i < vochtRows.length; i++) {
    if (!vochtRows[i][0]) continue;
    if (formatDateStr(vochtRows[i][1], tz) === datum) {
      dagTotaal += Number(vochtRows[i][4] || 0);
    }
  }

  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const agRows = agendaSheet.getDataRange().getValues();
  const autoKey = 'AUTO-VOCHT-' + datum;
  let foundRow = -1;
  for (let i = 1; i < agRows.length; i++) {
    if (String(agRows[i][0]) === autoKey) {
      foundRow = i + 1;
      break;
    }
  }

  if (dagTotaal <= 0) {
    if (foundRow > 0) agendaSheet.deleteRow(foundRow);
    return;
  }

  const titel = 'Vocht: ' + dagTotaal + ' ml';
  if (foundRow > 0) {
    agendaSheet.getRange(foundRow, 7).setValue(titel);
  } else {
    agendaSheet.appendRow([
      autoKey, 'SER-AUTO-VOCHT', datum, '', '', true,
      titel, 'Vocht', 'Geen', 'Automatisch gekoppeld vanuit Vocht', nuStr
    ]);
  }
}

function verwijderVocht(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VOCHT);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const datum = formatDateStr(values[i][1], tz);
      sheet.deleteRow(i + 1);
      upsertVochtAgendaDag(ss, datum, tz, Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}


function leerVoedingOptie(ss, maaltijd, product, hoeveelheid, kaliumMg, fosfaatMg, natriumMg, eiwitG) {
  const cleanProd = String(product || '').trim();
  if (!cleanProd) return;
  const sheet = ss.getSheetByName(SHEET_NAMES.VOEDING_OPTIES);
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1] || '').trim().toLowerCase() === cleanProd.toLowerCase()) {
      sheet.getRange(i + 1, 1, 1, 7).setValues([[
        maaltijd || rows[i][0] || 'Overig',
        cleanProd,
        hoeveelheid || rows[i][2] || '',
        Number(kaliumMg || 0),
        Number(fosfaatMg || 0),
        Number(natriumMg || 0),
        Number(eiwitG || 0)
      ]]);
      return;
    }
  }
  sheet.appendRow([
    maaltijd || 'Overig',
    cleanProd,
    hoeveelheid || '',
    Number(kaliumMg || 0),
    Number(fosfaatMg || 0),
    Number(natriumMg || 0),
    Number(eiwitG || 0)
  ]);
}

function upsertVoedingAgendaDag(ss, datum, tz, nuStr) {
  const voedingSheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  const rows = voedingSheet.getDataRange().getValues();
  let aantal = 0;
  let totKalium = 0;
  let totFosfaat = 0;
  let totEiwit = 0;

  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    if (formatDateStr(rows[i][1], tz) === datum) {
      aantal++;
      totKalium += Number(rows[i][6] || 0);
      totFosfaat += Number(rows[i][7] || 0);
      totEiwit += Number(rows[i][9] || 0);
    }
  }

  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const agRows = agendaSheet.getDataRange().getValues();
  const autoKey = 'AUTO-VOEDING-' + datum;
  let foundRow = -1;
  for (let i = 1; i < agRows.length; i++) {
    if (String(agRows[i][0]) === autoKey) {
      foundRow = i + 1;
      break;
    }
  }

  if (aantal <= 0) {
    if (foundRow > 0) agendaSheet.deleteRow(foundRow);
    return;
  }

  const titel = 'Voeding (' + aantal + 'x) • K:' + Math.round(totKalium) + 'mg P:' + Math.round(totFosfaat) + 'mg';
  const notitie = 'Kalium: ' + Math.round(totKalium) + ' mg | Fosfaat: ' + Math.round(totFosfaat) + ' mg | Eiwit: ' + Math.round(totEiwit) + ' g';

  if (foundRow > 0) {
    agendaSheet.getRange(foundRow, 7).setValue(titel);
    agendaSheet.getRange(foundRow, 10).setValue(notitie);
  } else {
    agendaSheet.appendRow([
      autoKey, 'SER-AUTO-VOEDING', datum, '', '', true,
      titel, 'Voeding', 'Geen', notitie, nuStr
    ]);
  }
}

function slaVoedingOp(entry) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const id = 'VD-' + Utilities.getUuid().slice(0, 8);
  const datum = entry.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const tijd = entry.tijd || Utilities.formatDate(nu, tz, 'HH:mm');
  const maaltijd = String(entry.maaltijd || 'Ontbijt').trim();
  const product = String(entry.product || 'Maaltijd').trim();
  const hoeveelheid = String(entry.hoeveelheid || '').trim();
  const kaliumMg = Number(entry.kaliumMg || 0);
  const fosfaatMg = Number(entry.fosfaatMg || 0);
  const natriumMg = Number(entry.natriumMg || 0);
  const eiwitG = Number(entry.eiwitG || 0);
  const notitie = String(entry.notitie || '').trim();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  sheet.appendRow([
    id, datum, tijd, maaltijd, product, hoeveelheid,
    kaliumMg, fosfaatMg, natriumMg, eiwitG, notitie, aangemaaktOp
  ]);

  leerVoedingOptie(ss, maaltijd, product, hoeveelheid, kaliumMg, fosfaatMg, natriumMg, eiwitG);
  upsertVoedingAgendaDag(ss, datum, tz, aangemaaktOp);

  SpreadsheetApp.flush();
  return { id, datum, tijd, maaltijd, product, hoeveelheid, kaliumMg, fosfaatMg, natriumMg, eiwitG, notitie };
}

function bewerkVoeding(entry) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const id = String(entry.id || '').trim();
  if (!id) throw new Error('Geen voeding-ID opgegeven.');

  const values = sheet.getDataRange().getValues();
  let foundRowIdx = -1;
  let oudeDatum = '';
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === id) {
      foundRowIdx = i + 1;
      oudeDatum = formatDateStr(values[i][1], tz);
      break;
    }
  }
  if (foundRowIdx === -1) throw new Error('Voedingregel niet gevonden: ' + id);

  const datum = formatDateStr(entry.datum || oudeDatum, tz);
  const tijd = String(entry.tijd || '').trim();
  const maaltijd = String(entry.maaltijd || 'Ontbijt').trim();
  const product = String(entry.product || '').trim();
  const hoeveelheid = String(entry.hoeveelheid || '').trim();
  const kaliumMg = Number(entry.kaliumMg || 0);
  const fosfaatMg = Number(entry.fosfaatMg || 0);
  const natriumMg = Number(entry.natriumMg || 0);
  const eiwitG = Number(entry.eiwitG || 0);
  const notitie = String(entry.notitie || '').trim();

  sheet.getRange(foundRowIdx, 1, 1, 12).setValues([[
    id, datum, tijd, maaltijd, product, hoeveelheid,
    kaliumMg, fosfaatMg, natriumMg, eiwitG, notitie, aangemaaktOp
  ]]);

  leerVoedingOptie(ss, maaltijd, product, hoeveelheid, kaliumMg, fosfaatMg, natriumMg, eiwitG);
  if (oudeDatum && oudeDatum !== datum) {
    upsertVoedingAgendaDag(ss, oudeDatum, tz, aangemaaktOp);
  }
  upsertVoedingAgendaDag(ss, datum, tz, aangemaaktOp);

  SpreadsheetApp.flush();
  return { id, datum, tijd, maaltijd, product, hoeveelheid, kaliumMg, fosfaatMg, natriumMg, eiwitG, notitie };
}

function verwijderVoeding(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const datum = formatDateStr(values[i][1], tz);
      sheet.deleteRow(i + 1);
      upsertVoedingAgendaDag(ss, datum, tz, Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'));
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
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const startDatum = rit.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const herhaling = rit.herhaling || 'Geen';
  const eindDatumHerhaling = rit.eindDatumHerhaling || '';
  const datums = genereerHerhaalData(startDatum, eindDatumHerhaling, herhaling, tz);
  const serieId = 'VSER-' + Utilities.getUuid().slice(0, 8);

  const bedrijf = String(rit.bedrijf || 'Prive').trim();
  const vervoerder = String(rit.vervoerder || 'Luuk').trim();
  const vanNaar = String(rit.vanNaar || '').trim();
  const afspraakTijd = String(rit.afspraakTijd || '').trim();
  const startTijd = String(rit.startTijd || '').trim();
  const stopTijd = String(rit.stopTijd || '').trim();
  const tussenstops = String(rit.tussenstops || '').trim();
  const kenteken = String(rit.kenteken || '').trim().toUpperCase();

  leerVervoerOptie(ss, 'vervoerstype', bedrijf);
  leerVervoerOptie(ss, 'vervoerder', vervoerder);
  leerVervoerOptie(ss, 'route', vanNaar);

  const routeLabel = vanNaar ? vanNaar : vervoerder;
  const titel = bedrijf + ': ' + routeLabel + (kenteken ? ' (' + kenteken + ')' : '');
  const beginAgenda = afspraakTijd || startTijd;
  const eindAgenda = stopTijd || startTijd || afspraakTijd;
  const heleDag = !beginAgenda;

  const extraInfo = [
    afspraakTijd ? ('Afspraak: ' + afspraakTijd) : '',
    startTijd ? ('Start: ' + startTijd) : '',
    stopTijd ? ('Stop: ' + stopTijd) : '',
    tussenstops ? ('Stops: ' + tussenstops) : ''
  ].filter(Boolean).join(' | ');

  let eersteRow = null;

  const vHeaders = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(v => String(v || '').trim());

  datums.forEach((dStr, idx) => {
    const id = 'RT-' + Utilities.getUuid().slice(0, 8) + '-' + idx;
    const rowMap = {
      id: id,
      serieId: serieId,
      datum: dStr,
      bedrijf: bedrijf,
      vervoerder: vervoerder,
      vanNaar: vanNaar,
      afspraakTijd: afspraakTijd,
      startTijd: startTijd,
      stopTijd: stopTijd,
      tussenstops: tussenstops,
      kenteken: kenteken,
      herhaling: herhaling,
      eindDatumHerhaling: eindDatumHerhaling,
      aangemaaktOp: aangemaaktOp
    };
    const rowValues = vHeaders.map(h => (h in rowMap) ? rowMap[h] : '');
    sheet.appendRow(rowValues);

    const agendaId = 'AF-' + id;
    agendaSheet.appendRow([
      agendaId,
      serieId,
      dStr,
      heleDag ? '' : beginAgenda,
      heleDag ? '' : eindAgenda,
      heleDag,
      titel,
      'Vervoer',
      herhaling,
      extraInfo || ('Vervoerder: ' + vervoerder),
      aangemaaktOp
    ]);

    if (idx === 0) {
      eersteRow = {
        id, serieId, datum: dStr, bedrijf, vervoerder, vanNaar,
        afspraakTijd, startTijd, stopTijd, tussenstops, kenteken,
        herhaling, eindDatumHerhaling, aantalRegels: datums.length
      };
    }
  });

  SpreadsheetApp.flush();
  return eersteRow || { aantalRegels: datums.length };
}


function bewerkRit(payload) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const id = String(payload.id || '').trim();
  if (!id) throw new Error('Geen rit-ID opgegeven om op te slaan.');

  const values = sheet.getDataRange().getValues();
  const vHeaders = values.length ? values[0].map(v => String(v || '').trim()) : [];

  let foundRowIdx = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === id) {
      foundRowIdx = i + 1;
      break;
    }
  }
  if (foundRowIdx === -1) throw new Error('Rit niet gevonden in tabblad Vervoer: ' + id);

  const existingRow = values[foundRowIdx - 1];
  const serieId = payload.serieId !== undefined ? String(payload.serieId || '') : String(existingRow[vHeaders.indexOf('serieId')] || '');
  const datum = formatDateStr(payload.datum || existingRow[vHeaders.indexOf('datum')], tz);
  const bedrijf = String(payload.bedrijf !== undefined ? payload.bedrijf : 'Prive').trim();
  const vervoerder = String(payload.vervoerder !== undefined ? payload.vervoerder : 'Luuk').trim();
  const vanNaar = String(payload.vanNaar !== undefined ? payload.vanNaar : '').trim();
  const afspraakTijd = String(payload.afspraakTijd !== undefined ? payload.afspraakTijd : '').trim();
  const startTijd = String(payload.startTijd !== undefined ? payload.startTijd : '').trim();
  const stopTijd = String(payload.stopTijd !== undefined ? payload.stopTijd : '').trim();
  const tussenstops = String(payload.tussenstops !== undefined ? payload.tussenstops : '').trim();
  const kenteken = String(payload.kenteken !== undefined ? payload.kenteken : '').trim().toUpperCase();
  const herhaling = String(payload.herhaling !== undefined ? payload.herhaling : 'Geen').trim();
  const eindDatumHerhaling = formatDateStr(payload.eindDatumHerhaling !== undefined ? payload.eindDatumHerhaling : '', tz);

  leerVervoerOptie(ss, 'vervoerstype', bedrijf);
  leerVervoerOptie(ss, 'vervoerder', vervoerder);
  leerVervoerOptie(ss, 'route', vanNaar);

  const rowMap = {
    id: id,
    serieId: serieId,
    datum: datum,
    bedrijf: bedrijf,
    vervoerder: vervoerder,
    vanNaar: vanNaar,
    afspraakTijd: afspraakTijd,
    startTijd: startTijd,
    stopTijd: stopTijd,
    tussenstops: tussenstops,
    kenteken: kenteken,
    herhaling: herhaling,
    eindDatumHerhaling: eindDatumHerhaling,
    aangemaaktOp: aangemaaktOp
  };

  const newRowValues = vHeaders.map((h, idx) => (h in rowMap) ? rowMap[h] : existingRow[idx]);
  sheet.getRange(foundRowIdx, 1, 1, vHeaders.length).setValues([newRowValues]);

  // Update bijbehorende regel in Agenda indien aanwezig
  const routeLabel = vanNaar ? vanNaar : vervoerder;
  const titel = bedrijf + ': ' + routeLabel + (kenteken ? ' (' + kenteken + ')' : '');
  const beginAgenda = afspraakTijd || startTijd;
  const eindAgenda = stopTijd || startTijd || afspraakTijd;
  const heleDag = !beginAgenda;
  const extraInfo = [
    afspraakTijd ? ('Afspraak: ' + afspraakTijd) : '',
    startTijd ? ('Start: ' + startTijd) : '',
    stopTijd ? ('Stop: ' + stopTijd) : '',
    tussenstops ? ('Stops: ' + tussenstops) : ''
  ].filter(Boolean).join(' | ');

  const agValues = agendaSheet.getDataRange().getValues();
  const targetAgId = 'AF-' + id;
  for (let j = 1; j < agValues.length; j++) {
    if (String(agValues[j][0]).trim() === targetAgId) {
      agendaSheet.getRange(j + 1, 3, 1, 8).setValues([[
        datum,
        heleDag ? '' : beginAgenda,
        heleDag ? '' : eindAgenda,
        heleDag,
        titel,
        'Vervoer',
        herhaling,
        extraInfo || ('Vervoerder: ' + vervoerder)
      ]]);
      break;
    }
  }

  SpreadsheetApp.flush();
  return { id, datum, bedrijf, vervoerder, vanNaar, afspraakTijd, startTijd, stopTijd, tussenstops, kenteken, herhaling, eindDatumHerhaling };
}

function verwijderRit(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      const agValues = agendaSheet.getDataRange().getValues();
      const targetAgId = 'AF-' + String(id);
      for (let j = agValues.length - 1; j >= 1; j--) {
        if (String(agValues[j][0]) === targetAgId) {
          agendaSheet.deleteRow(j + 1);
        }
      }
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function verwijderRitReeks(payload) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.VERVOER);
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const values = sheet.getDataRange().getValues();
  const vHeaders = values[0].map(String);
  const idxSerie = vHeaders.indexOf('serieId');
  const idxDatum = vHeaders.indexOf('datum');

  const bereik = payload.bereik || 'deze';
  const targetId = String(payload.id || '');
  const targetSerieId = String(payload.serieId || '');
  const refDatum = String(payload.datum || '');

  const verwijderdeIds = [];
  const rijen = [];

  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    const rowId = String(r[0]);
    const rowSerie = idxSerie >= 0 ? String(r[idxSerie] || '') : '';
    const rowDatum = formatDateStr(idxDatum >= 0 ? r[idxDatum] : r[1], tz);

    const match =
      (bereik === 'deze' && rowId === targetId) ||
      (bereik === 'volgende' && ((targetSerieId && rowSerie === targetSerieId && rowDatum >= refDatum) || rowId === targetId)) ||
      (bereik === 'alle' && ((targetSerieId && rowSerie === targetSerieId) || rowId === targetId));

    if (match) {
      rijen.push(i + 1);
      verwijderdeIds.push('AF-' + rowId);
    }
  }

  for (let j = rijen.length - 1; j >= 0; j--) {
    sheet.deleteRow(rijen[j]);
  }

  if (verwijderdeIds.length) {
    const idSet = new Set(verwijderdeIds);
    const agValues = agendaSheet.getDataRange().getValues();
    for (let k = agValues.length - 1; k >= 1; k--) {
      if (idSet.has(String(agValues[k][0]))) {
        agendaSheet.deleteRow(k + 1);
      }
    }
  }

  SpreadsheetApp.flush();
  return { aantalVerwijderd: rijen.length };
}
