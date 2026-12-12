const SHEET_NAMES = {
  AGENDA: 'Agenda',
  VOCHT: 'Vocht',
  VOEDING: 'Voeding',
  VOEDING_OPTIES: 'VoedingOpties',
  VERVOER: 'Vervoer',
  VERVOER_OPTIES: 'VervoerOpties',
  DIALYSE: 'Dialyse',
  VERPLEGING: 'Verpleging',
  BLOEDDRUK: 'Bloeddruk',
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
      case 'slaDialyseOp':
        result = slaDialyseOp(payload);
        break;
      case 'bewerkDialyse':
        result = bewerkDialyse(payload);
        break;
      case 'verwijderDialyse':
        result = verwijderDialyse(payload.id);
        break;
      case 'verwijderDialyseReeks':
        result = verwijderDialyseReeks(payload.serieId);
        break;
      case 'slaBloeddrukOp':
        result = slaBloeddrukOp(payload);
        break;
      case 'bewerkBloeddruk':
        result = bewerkBloeddruk(payload);
        break;
      case 'verwijderBloeddruk':
        result = verwijderBloeddruk(payload.id);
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
  const voedingKoppen = [
    'id', 'datum', 'tijd', 'maaltijd',
    'item1', 'waarde1', 'item2', 'waarde2', 'item3', 'waarde3', 'item4', 'waarde4',
    'totaalWaarde', 'notitie', 'aangemaaktOp'
  ];
  if (!voedingSheet) {
    voedingSheet = ss.insertSheet(SHEET_NAMES.VOEDING);
    voedingSheet.appendRow(voedingKoppen);
  } else {
    const lastCol = voedingSheet.getLastColumn();
    if (lastCol === 0) {
      voedingSheet.appendRow(voedingKoppen);
    } else {
      const huidige = voedingSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
      voedingKoppen.forEach(k => {
        if (huidige.indexOf(k) === -1) {
          const nc = voedingSheet.getLastColumn() + 1;
          voedingSheet.getRange(1, nc).setValue(k);
          huidige.push(k);
        }
      });
    }
  }

  let voedingOptiesSheet = ss.getSheetByName(SHEET_NAMES.VOEDING_OPTIES);
  if (!voedingOptiesSheet) {
    voedingOptiesSheet = ss.insertSheet(SHEET_NAMES.VOEDING_OPTIES);
    voedingOptiesSheet.appendRow(['maaltijd', 'item', 'waarde']);
    const defaults = [
      ['Ontbijt', 'Boterhammen', 2],
      ['Ontbijt', 'Kaas', 30],
      ['Ontbijt', 'Beschuit', 2],
      ['Ontbijt', 'Jam', 20],
      ['Lunch', 'Boterhammen', 2],
      ['Lunch', 'Kipfilet', 35],
      ['Lunch', 'Kop soep', 150],
      ['Dinner', 'Aardappelen', 150],
      ['Dinner', 'Groente', 150],
      ['Dinner', 'Vlees', 100],
      ['Dinner', 'Pasta / Rijst', 150],
      ['Tussendoortje', 'Fruit', 1],
      ['Tussendoortje', 'Kwark / Yoghurt', 150],
      ['Tussendoortje', 'Koekje / Crackers', 2]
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

  let dialyseSheet = ss.getSheetByName(SHEET_NAMES.DIALYSE);
  const dialyseKoppen = [
    'id', 'serieId', 'status', 'herhaling', 'datum',
    'afspraakDatumTijd', 'startDatumTijd', 'stopDatumTijd', 'duurUurMin',
    'preGewichtKg', 'droogGewichtKg', 'postGewichtKg', 'ufAdviesL',
    'ufIngesteldL', 'ufWerkelijkL', 'geschatGewichtKg',
    'kant', 'bed', 'machine', 'verpleging',
    'fragmin2500', 'fragmin5000', 'shuntflowMlMin',
    'epo', 'venofer', 'shuntflowMeting', 'verslag', 'aangemaaktOp'
  ];
  if (!dialyseSheet) {
    dialyseSheet = ss.insertSheet(SHEET_NAMES.DIALYSE);
    dialyseSheet.appendRow(dialyseKoppen);
  }

  let verplegingSheet = ss.getSheetByName(SHEET_NAMES.VERPLEGING);
  if (!verplegingSheet) {
    verplegingSheet = ss.insertSheet(SHEET_NAMES.VERPLEGING);
    verplegingSheet.appendRow(['naam']);
  }

  let bloeddrukSheet = ss.getSheetByName(SHEET_NAMES.BLOEDDRUK);
  if (!bloeddrukSheet) {
    bloeddrukSheet = ss.insertSheet(SHEET_NAMES.BLOEDDRUK);
    bloeddrukSheet.appendRow([
      'id', 'datum', 'tijd', 'moment', 'systolisch', 'diastolisch', 'pols', 'notitie', 'aangemaaktOp'
    ]);
  }

  let instSheet = ss.getSheetByName(SHEET_NAMES.INSTELLINGEN);
  if (!instSheet) {
    instSheet = ss.insertSheet(SHEET_NAMES.INSTELLINGEN);
    instSheet.appendRow(['sleutel', 'waarde']);
    instSheet.appendRow(['daglimietVochtMl', 1000]);
    instSheet.appendRow(['droogGewichtKg', 118.0]);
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

  const voedingSheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  const voedingValues = voedingSheet.getDataRange().getValues();
  const vdHeaders = voedingValues.length ? voedingValues[0].map(v => String(v || '').trim()) : [];
  const colIdx = (name, fallback) => {
    const idx = vdHeaders.indexOf(name);
    return idx >= 0 ? idx : fallback;
  };

  const iDatum = colIdx('datum', 1);
  const iTijd = colIdx('tijd', 2);
  const iMaaltijd = colIdx('maaltijd', 3);
  const iItem1 = colIdx('item1', 4);
  const iWaarde1 = colIdx('waarde1', 5);
  const iItem2 = colIdx('item2', 6);
  const iWaarde2 = colIdx('waarde2', 7);
  const iItem3 = colIdx('item3', 8);
  const iWaarde3 = colIdx('waarde3', 9);
  const iItem4 = colIdx('item4', 10);
  const iWaarde4 = colIdx('waarde4', 11);
  const iTotaal = colIdx('totaalWaarde', 12);
  const iNotitie = colIdx('notitie', 13);

  const voedingEntries = [];
  for (let i = 1; i < voedingValues.length; i++) {
    const r = voedingValues[i];
    if (!r[0]) continue;
    const items = [
      { item: String(r[iItem1] || '').trim(), waarde: r[iWaarde1] === '' || r[iWaarde1] === undefined ? '' : Number(r[iWaarde1] || 0) },
      { item: String(r[iItem2] || '').trim(), waarde: r[iWaarde2] === '' || r[iWaarde2] === undefined ? '' : Number(r[iWaarde2] || 0) },
      { item: String(r[iItem3] || '').trim(), waarde: r[iWaarde3] === '' || r[iWaarde3] === undefined ? '' : Number(r[iWaarde3] || 0) },
      { item: String(r[iItem4] || '').trim(), waarde: r[iWaarde4] === '' || r[iWaarde4] === undefined ? '' : Number(r[iWaarde4] || 0) }
    ];
    const berekendTotaal = items.reduce((acc, it) => acc + (it.waarde === '' ? 0 : Number(it.waarde || 0)), 0);
    const totaalWaarde = (r[iTotaal] !== '' && r[iTotaal] !== undefined) ? Number(r[iTotaal] || 0) : berekendTotaal;

    voedingEntries.push({
      id: String(r[0]),
      datum: formatDateStr(r[iDatum], tz),
      tijd: formatTimeStr(r[iTijd], tz),
      maaltijd: String(r[iMaaltijd] || 'Ontbijt'),
      items: items,
      totaalWaarde: totaalWaarde,
      notitie: String(r[iNotitie] || '')
    });
  }

  const vOptValues = ss.getSheetByName(SHEET_NAMES.VOEDING_OPTIES).getDataRange().getValues();
  const optMap = new Map();

  const voegOptieToe = (maaltijd, item, waarde) => {
    const cleanItem = String(item || '').trim();
    if (!cleanItem) return;
    const key = cleanItem.toLowerCase();
    const numVal = (waarde === '' || waarde === undefined) ? 0 : Number(waarde || 0);
    if (!optMap.has(key)) {
      optMap.set(key, {
        maaltijd: String(maaltijd || 'Ontbijt').trim(),
        item: cleanItem,
        waarde: numVal
      });
    } else if (numVal > 0) {
      optMap.get(key).waarde = numVal;
    }
  };

  for (let i = 1; i < vOptValues.length; i++) {
    const r = vOptValues[i];
    voegOptieToe(r[0], r[1], r[2]);
  }
  voedingEntries.forEach(entry => {
    (entry.items || []).forEach(it => {
      voegOptieToe(entry.maaltijd, it.item, it.waarde);
    });
  });

  const voedingOpties = Array.from(optMap.values());

  const instRows = ss.getSheetByName(SHEET_NAMES.INSTELLINGEN).getDataRange().getValues();
  let droogGewichtKg = 118.0;
  for (let i = 1; i < instRows.length; i++) {
    if (String(instRows[i][0]).trim() === 'droogGewichtKg') {
      const parsed = Number(instRows[i][1]);
      if (!isNaN(parsed) && parsed > 0) droogGewichtKg = parsed;
    }
  }

  const dSheet = ss.getSheetByName(SHEET_NAMES.DIALYSE);
  const dValues = dSheet.getDataRange().getValues();
  const dHeaders = dValues.length ? dValues[0].map(v => String(v || '').trim()) : [];
  const dCol = (name, fallback) => {
    const idx = dHeaders.indexOf(name);
    return idx >= 0 ? idx : fallback;
  };
  const dialyseSessies = [];
  const verplegingSet = new Set();

  for (let i = 1; i < dValues.length; i++) {
    const r = dValues[i];
    if (!r[0]) continue;
    const vNaam = String(r[dCol('verpleging', 19)] || '').trim();
    if (vNaam) verplegingSet.add(vNaam);
    dialyseSessies.push({
      id: String(r[dCol('id', 0)]),
      serieId: String(r[dCol('serieId', 1)] || ''),
      status: String(r[dCol('status', 2)] || 'Open'),
      herhaling: String(r[dCol('herhaling', 3)] || 'Geen'),
      datum: formatDateStr(r[dCol('datum', 4)], tz),
      afspraakDatumTijd: String(r[dCol('afspraakDatumTijd', 5)] || ''),
      startDatumTijd: String(r[dCol('startDatumTijd', 6)] || ''),
      stopDatumTijd: String(r[dCol('stopDatumTijd', 7)] || ''),
      duurUurMin: String(r[dCol('duurUurMin', 8)] || '00:00'),
      preGewichtKg: r[dCol('preGewichtKg', 9)] === '' ? '' : Number(r[dCol('preGewichtKg', 9)] || 0),
      droogGewichtKg: r[dCol('droogGewichtKg', 10)] === '' ? droogGewichtKg : Number(r[dCol('droogGewichtKg', 10)] || droogGewichtKg),
      postGewichtKg: r[dCol('postGewichtKg', 11)] === '' ? '' : Number(r[dCol('postGewichtKg', 11)] || 0),
      ufAdviesL: r[dCol('ufAdviesL', 12)] === '' ? '' : Number(r[dCol('ufAdviesL', 12)] || 0),
      ufIngesteldL: r[dCol('ufIngesteldL', 13)] === '' ? '' : Number(r[dCol('ufIngesteldL', 13)] || 0),
      ufWerkelijkL: r[dCol('ufWerkelijkL', 14)] === '' ? '' : Number(r[dCol('ufWerkelijkL', 14)] || 0),
      geschatGewichtKg: r[dCol('geschatGewichtKg', 15)] === '' ? '' : Number(r[dCol('geschatGewichtKg', 15)] || 0),
      kant: String(r[dCol('kant', 16)] || ''),
      bed: String(r[dCol('bed', 17)] || ''),
      machine: String(r[dCol('machine', 18)] || ''),
      verpleging: vNaam,
      fragmin2500: Number(r[dCol('fragmin2500', 20)] || 0),
      fragmin5000: Number(r[dCol('fragmin5000', 21)] || 0),
      shuntflowMlMin: r[dCol('shuntflowMlMin', 22)] === '' ? '' : Number(r[dCol('shuntflowMlMin', 22)] || 0),
      epo: Boolean(r[dCol('epo', 23)]),
      venofer: Boolean(r[dCol('venofer', 24)]),
      shuntflowMeting: Boolean(r[dCol('shuntflowMeting', 25)]),
      verslag: String(r[dCol('verslag', 26)] || '')
    });
  }

  const vpRows = ss.getSheetByName(SHEET_NAMES.VERPLEGING).getDataRange().getValues();
  for (let i = 1; i < vpRows.length; i++) {
    const nm = String(vpRows[i][0] || '').trim();
    if (nm) verplegingSet.add(nm);
  }

  const bdRows = ss.getSheetByName(SHEET_NAMES.BLOEDDRUK).getDataRange().getValues();
  const bloeddrukEntries = [];
  for (let i = 1; i < bdRows.length; i++) {
    const r = bdRows[i];
    if (!r[0]) continue;
    bloeddrukEntries.push({
      id: String(r[0]),
      datum: formatDateStr(r[1], tz),
      tijd: formatTimeStr(r[2], tz),
      moment: String(r[3] || 'Dialyse'),
      systolisch: Number(r[4] || 0),
      diastolisch: Number(r[5] || 0),
      pols: Number(r[6] || 0),
      notitie: String(r[7] || '')
    });
  }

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
    dialyseSessies: dialyseSessies,
    verplegingOpties: Array.from(verplegingSet),
    bloeddrukEntries: bloeddrukEntries,
    daglimietVochtMl: daglimietVochtMl,
    droogGewichtKg: droogGewichtKg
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


function leerVoedingOptie(ss, maaltijd, item, waarde) {
  const cleanItem = String(item || '').trim();
  if (!cleanItem) return;
  const sheet = ss.getSheetByName(SHEET_NAMES.VOEDING_OPTIES);
  const rows = sheet.getDataRange().getValues();
  const numVal = (waarde === '' || waarde === undefined) ? 0 : Number(waarde || 0);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1] || '').trim().toLowerCase() === cleanItem.toLowerCase()) {
      sheet.getRange(i + 1, 1, 1, 3).setValues([[
        maaltijd || rows[i][0] || 'Ontbijt',
        cleanItem,
        numVal
      ]]);
      return;
    }
  }
  sheet.appendRow([maaltijd || 'Ontbijt', cleanItem, numVal]);
}

function normaliseerVoedingItems(entry) {
  const rawItems = Array.isArray(entry.items) ? entry.items : [];
  const res = [];
  for (let i = 0; i < 4; i++) {
    const src = rawItems[i] || {};
    const naam = String(src.item !== undefined ? src.item : (i === 0 ? (entry.product || '') : '')).trim();
    const rawW = src.waarde !== undefined ? src.waarde : (i === 0 ? (entry.waarde ?? entry.hoeveelheid ?? '') : '');
    const numW = (rawW === '' || rawW === null || rawW === undefined) ? '' : Number(rawW);
    res.push({
      item: naam,
      waarde: (numW === '' || isNaN(numW)) ? '' : numW
    });
  }
  return res;
}

function upsertVoedingAgendaDag(ss, datum, tz, nuStr) {
  const voedingSheet = ss.getSheetByName(SHEET_NAMES.VOEDING);
  const rows = voedingSheet.getDataRange().getValues();
  const headers = rows.length ? rows[0].map(v => String(v || '').trim()) : [];
  const idxDatum = headers.indexOf('datum') >= 0 ? headers.indexOf('datum') : 1;
  const idxMaaltijd = headers.indexOf('maaltijd') >= 0 ? headers.indexOf('maaltijd') : 3;
  const idxItem1 = headers.indexOf('item1') >= 0 ? headers.indexOf('item1') : 4;
  const idxW1 = headers.indexOf('waarde1') >= 0 ? headers.indexOf('waarde1') : 5;
  const idxItem2 = headers.indexOf('item2') >= 0 ? headers.indexOf('item2') : 6;
  const idxW2 = headers.indexOf('waarde2') >= 0 ? headers.indexOf('waarde2') : 7;
  const idxItem3 = headers.indexOf('item3') >= 0 ? headers.indexOf('item3') : 8;
  const idxW3 = headers.indexOf('waarde3') >= 0 ? headers.indexOf('waarde3') : 9;
  const idxItem4 = headers.indexOf('item4') >= 0 ? headers.indexOf('item4') : 10;
  const idxW4 = headers.indexOf('waarde4') >= 0 ? headers.indexOf('waarde4') : 11;

  let aantal = 0;
  let dagTotaal = 0;
  const namen = [];

  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    if (formatDateStr(rows[i][idxDatum], tz) === datum) {
      aantal++;
      const pairs = [
        [rows[i][idxItem1], rows[i][idxW1]],
        [rows[i][idxItem2], rows[i][idxW2]],
        [rows[i][idxItem3], rows[i][idxW3]],
        [rows[i][idxItem4], rows[i][idxW4]]
      ];
      pairs.forEach(p => {
        const nm = String(p[0] || '').trim();
        const wl = Number(p[1] || 0);
        if (nm) namen.push(nm);
        dagTotaal += isNaN(wl) ? 0 : wl;
      });
      if ( namen.length === 0 && rows[i][idxMaaltijd] ) {
        namen.push(String(rows[i][idxMaaltijd]).trim());
      }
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

  const titel = 'Voeding (' + aantal + 'x): ' + namen.slice(0, 3).join(', ') + (dagTotaal > 0 ? ' • Totaal: ' + Math.round(dagTotaal * 10) / 10 : '');
  const notitie = namen.join(' | ');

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
  const items = normaliseerVoedingItems(entry);
  const notitie = String(entry.notitie || '').trim();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const totaalWaarde = items.reduce((acc, it) => acc + (it.waarde === '' ? 0 : Number(it.waarde || 0)), 0);
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(v => String(v || '').trim());

  const rowMap = {
    id: id,
    datum: datum,
    tijd: tijd,
    maaltijd: maaltijd,
    item1: items[0].item,
    waarde1: items[0].waarde,
    item2: items[1].item,
    waarde2: items[1].waarde,
    item3: items[2].item,
    waarde3: items[2].waarde,
    item4: items[3].item,
    waarde4: items[3].waarde,
    totaalWaarde: totaalWaarde,
    notitie: notitie,
    aangemaaktOp: aangemaaktOp
  };

  sheet.appendRow(headers.map(h => (h in rowMap) ? rowMap[h] : ''));

  items.forEach(it => {
    if (it.item) leerVoedingOptie(ss, maaltijd, it.item, it.waarde);
  });

  upsertVoedingAgendaDag(ss, datum, tz, aangemaaktOp);
  SpreadsheetApp.flush();
  return { id, datum, tijd, maaltijd, items, totaalWaarde, notitie };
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
  const headers = values.length ? values[0].map(v => String(v || '').trim()) : [];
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

  const existingRow = values[foundRowIdx - 1];
  const datum = formatDateStr(entry.datum || oudeDatum, tz);
  const tijd = String(entry.tijd || '').trim();
  const maaltijd = String(entry.maaltijd || 'Ontbijt').trim();
  const items = normaliseerVoedingItems(entry);
  const notitie = String(entry.notitie || '').trim();
  const totaalWaarde = items.reduce((acc, it) => acc + (it.waarde === '' ? 0 : Number(it.waarde || 0)), 0);

  const rowMap = {
    id: id,
    datum: datum,
    tijd: tijd,
    maaltijd: maaltijd,
    item1: items[0].item,
    waarde1: items[0].waarde,
    item2: items[1].item,
    waarde2: items[1].waarde,
    item3: items[2].item,
    waarde3: items[2].waarde,
    item4: items[3].item,
    waarde4: items[3].waarde,
    totaalWaarde: totaalWaarde,
    notitie: notitie,
    aangemaaktOp: aangemaaktOp
  };

  const newRowValues = headers.map((h, idx) => (h in rowMap) ? rowMap[h] : existingRow[idx]);
  sheet.getRange(foundRowIdx, 1, 1, headers.length).setValues([newRowValues]);

  items.forEach(it => {
    if (it.item) leerVoedingOptie(ss, maaltijd, it.item, it.waarde);
  });

  if (oudeDatum && oudeDatum !== datum) {
    upsertVoedingAgendaDag(ss, oudeDatum, tz, aangemaaktOp);
  }
  upsertVoedingAgendaDag(ss, datum, tz, aangemaaktOp);

  SpreadsheetApp.flush();
  return { id, datum, tijd, maaltijd, items, totaalWaarde, notitie };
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


function leerVerplegingNaam(ss, naam) {
  const parts = String(naam || '').split(',').map(p => p.trim()).filter(Boolean);
  if (!parts.length) return;
  const sheet = ss.getSheetByName(SHEET_NAMES.VERPLEGING);
  const rows = sheet.getDataRange().getValues();
  const bestaand = new Set();
  for (let i = 1; i < rows.length; i++) {
    const val = String(rows[i][0] || '').trim().toLowerCase();
    if (val) bestaand.add(val);
  }
  parts.forEach(clean => {
    const key = clean.toLowerCase();
    if (!bestaand.has(key)) {
      bestaand.add(key);
      sheet.appendRow([clean]);
    }
  });
}

function berekenDuurUurMin(startStr, stopStr) {
  if (!startStr || !stopStr) return '00:00';
  const s = new Date(startStr);
  const e = new Date(stopStr);
  if (isNaN(s.getTime()) || isNaN(e.getTime()) || e <= s) return '00:00';
  const diffMin = Math.round((e.getTime() - s.getTime()) / 60000);
  const hh = String(Math.floor(diffMin / 60)).padStart(2, '0');
  const mm = String(diffMin % 60).padStart(2, '0');
  return hh + ':' + mm;
}

function haalDatumUitDatetimeLocal(dtStr, fallbackDatum, tz) {
  if (dtStr && String(dtStr).length >= 10) {
    return String(dtStr).slice(0, 10);
  }
  return fallbackDatum || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
}

function haalTijdUitDatetimeLocal(dtStr) {
  if (dtStr && String(dtStr).indexOf('T') >= 0) {
    return String(dtStr).split('T')[1].slice(0, 5);
  }
  return '';
}

function upsertDialyseAgendaRegel(ss, sessie, tz, nuStr) {
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const agValues = agendaSheet.getDataRange().getValues();
  const targetId = 'DL-' + sessie.id;
  let foundRow = -1;
  for (let i = 1; i < agValues.length; i++) {
    if (String(agValues[i][0]).trim() === targetId) {
      foundRow = i + 1;
      break;
    }
  }
  const startT = haalTijdUitDatetimeLocal(sessie.startDatumTijd) || haalTijdUitDatetimeLocal(sessie.afspraakDatumTijd);
  const stopT = haalTijdUitDatetimeLocal(sessie.stopDatumTijd) || startT;
  const titel = 'Dialyse (' + (sessie.status || 'Open') + ')' + (sessie.ufWerkelijkL !== '' ? ' • UF:' + sessie.ufWerkelijkL + 'L' : '');
  const notitie = [
    sessie.verpleging ? ('Verpleging: ' + sessie.verpleging) : '',
    sessie.machine ? ('Machine: ' + sessie.machine) : '',
    sessie.bed ? ('Bed: ' + sessie.bed) : '',
    sessie.verslag || ''
  ].filter(Boolean).join(' | ');

  if (foundRow > 0) {
    agendaSheet.getRange(foundRow, 2, 1, 9).setValues([[
      sessie.serieId || '',
      sessie.datum,
      startT,
      stopT,
      false,
      titel,
      'Dialyse',
      sessie.herhaling || 'Geen',
      notitie
    ]]);
  } else {
    agendaSheet.appendRow([
      targetId,
      sessie.serieId || '',
      sessie.datum,
      startT,
      stopT,
      false,
      titel,
      'Dialyse',
      sessie.herhaling || 'Geen',
      notitie,
      nuStr
    ]);
  }
}

function slaDialyseOp(payload) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.DIALYSE);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');
  const vandaagStr = Utilities.formatDate(nu, tz, 'yyyy-MM-dd');

  const herhaling = String(payload.herhaling || 'Geen').trim();
  const startDt = String(payload.startDatumTijd || '').trim();
  const stopDt = String(payload.stopDatumTijd || '').trim();
  const afspraakDt = String(payload.afspraakDatumTijd || '').trim();
  const basisDatum = haalDatumUitDatetimeLocal(startDt || afspraakDt, payload.datum || vandaagStr, tz);
  const duurStr = payload.duurUurMin || berekenDuurUurMin(startDt, stopDt);

  const verplegingNaam = String(payload.verpleging || '').trim();
  if (verplegingNaam) leerVerplegingNaam(ss, verplegingNaam);

  const datums = genereerHerhaalData(basisDatum, payload.eindDatumHerhaling || '', herhaling, tz);
  const serieId = datums.length > 1 ? ('DLSER-' + Utilities.getUuid().slice(0, 8)) : '';
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(v => String(v || '').trim());

  const numOrEmpty = (v) => (v === '' || v === null || v === undefined) ? '' : Number(v);

  let eersteSessie = null;
  datums.forEach((d, idx) => {
    const id = 'DL-' + Utilities.getUuid().slice(0, 8);
    const shiftDt = (isoStr) => {
      if (!isoStr || isoStr.length < 10) return '';
      return d + isoStr.slice(10);
    };
    const rowObj = {
      id: id,
      serieId: serieId,
      status: String(payload.status || 'Open').trim(),
      herhaling: herhaling,
      datum: d,
      afspraakDatumTijd: idx === 0 ? afspraakDt : shiftDt(afspraakDt),
      startDatumTijd: idx === 0 ? startDt : shiftDt(startDt),
      stopDatumTijd: idx === 0 ? stopDt : shiftDt(stopDt),
      duurUurMin: duurStr,
      preGewichtKg: numOrEmpty(payload.preGewichtKg),
      droogGewichtKg: numOrEmpty(payload.droogGewichtKg),
      postGewichtKg: numOrEmpty(payload.postGewichtKg),
      ufAdviesL: numOrEmpty(payload.ufAdviesL),
      ufIngesteldL: numOrEmpty(payload.ufIngesteldL),
      ufWerkelijkL: numOrEmpty(payload.ufWerkelijkL),
      geschatGewichtKg: numOrEmpty(payload.geschatGewichtKg),
      kant: String(payload.kant || '').trim(),
      bed: String(payload.bed || '').trim(),
      machine: String(payload.machine || '').trim(),
      verpleging: verplegingNaam,
      fragmin2500: Number(payload.fragmin2500 || 0),
      fragmin5000: Number(payload.fragmin5000 || 0),
      shuntflowMlMin: numOrEmpty(payload.shuntflowMlMin),
      epo: Boolean(payload.epo),
      venofer: Boolean(payload.venofer),
      shuntflowMeting: Boolean(payload.shuntflowMeting),
      verslag: String(payload.verslag || '').trim(),
      aangemaaktOp: aangemaaktOp
    };

    sheet.appendRow(headers.map(h => (h in rowObj) ? rowObj[h] : ''));
    upsertDialyseAgendaRegel(ss, rowObj, tz, aangemaaktOp);
    if (!eersteSessie) eersteSessie = rowObj;
  });

  SpreadsheetApp.flush();
  return eersteSessie || { ok: true };
}

function bewerkDialyse(payload) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.DIALYSE);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const id = String(payload.id || '').trim();
  if (!id) throw new Error('Geen dialyse-ID opgegeven.');

  const values = sheet.getDataRange().getValues();
  const headers = values.length ? values[0].map(v => String(v || '').trim()) : [];
  let foundRowIdx = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === id) {
      foundRowIdx = i + 1;
      break;
    }
  }
  if (foundRowIdx === -1) throw new Error('Dialysesessie niet gevonden: ' + id);

  const existingRow = values[foundRowIdx - 1];
  const startDt = String(payload.startDatumTijd !== undefined ? payload.startDatumTijd : '').trim();
  const stopDt = String(payload.stopDatumTijd !== undefined ? payload.stopDatumTijd : '').trim();
  const afspraakDt = String(payload.afspraakDatumTijd !== undefined ? payload.afspraakDatumTijd : '').trim();
  const datum = formatDateStr(payload.datum || haalDatumUitDatetimeLocal(startDt || afspraakDt, existingRow[4], tz), tz);
  const duurStr = payload.duurUurMin || berekenDuurUurMin(startDt, stopDt);

  const verplegingNaam = String(payload.verpleging || '').trim();
  if (verplegingNaam) leerVerplegingNaam(ss, verplegingNaam);

  const numOrEmpty = (v) => (v === '' || v === null || v === undefined) ? '' : Number(v);

  const rowObj = {
    id: id,
    serieId: payload.serieId !== undefined ? String(payload.serieId || '') : String(existingRow[1] || ''),
    status: String(payload.status || 'Open').trim(),
    herhaling: String(payload.herhaling || 'Geen').trim(),
    datum: datum,
    afspraakDatumTijd: afspraakDt,
    startDatumTijd: startDt,
    stopDatumTijd: stopDt,
    duurUurMin: duurStr,
    preGewichtKg: numOrEmpty(payload.preGewichtKg),
    droogGewichtKg: numOrEmpty(payload.droogGewichtKg),
    postGewichtKg: numOrEmpty(payload.postGewichtKg),
    ufAdviesL: numOrEmpty(payload.ufAdviesL),
    ufIngesteldL: numOrEmpty(payload.ufIngesteldL),
    ufWerkelijkL: numOrEmpty(payload.ufWerkelijkL),
    geschatGewichtKg: numOrEmpty(payload.geschatGewichtKg),
    kant: String(payload.kant || '').trim(),
    bed: String(payload.bed || '').trim(),
    machine: String(payload.machine || '').trim(),
    verpleging: verplegingNaam,
    fragmin2500: Number(payload.fragmin2500 || 0),
    fragmin5000: Number(payload.fragmin5000 || 0),
    shuntflowMlMin: numOrEmpty(payload.shuntflowMlMin),
    epo: Boolean(payload.epo),
    venofer: Boolean(payload.venofer),
    shuntflowMeting: Boolean(payload.shuntflowMeting),
    verslag: String(payload.verslag || '').trim(),
    aangemaaktOp: aangemaaktOp
  };

  const newRowValues = headers.map((h, idx) => (h in rowObj) ? rowObj[h] : existingRow[idx]);
  sheet.getRange(foundRowIdx, 1, 1, headers.length).setValues([newRowValues]);
  upsertDialyseAgendaRegel(ss, rowObj, tz, aangemaaktOp);

  SpreadsheetApp.flush();
  return rowObj;
}

function verwijderDialyse(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.DIALYSE);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const agValues = agendaSheet.getDataRange().getValues();
  for (let j = 1; j < agValues.length; j++) {
    if (String(agValues[j][0]).trim() === 'DL-' + String(id)) {
      agendaSheet.deleteRow(j + 1);
      break;
    }
  }
  SpreadsheetApp.flush();
  return { ok: true };
}

function verwijderDialyseReeks(serieId) {
  if (!serieId) return { ok: false };
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.DIALYSE);
  const values = sheet.getDataRange().getValues();
  const verwijderdeIds = [];
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][1]) === String(serieId)) {
      verwijderdeIds.push('DL-' + String(values[i][0]));
      sheet.deleteRow(i + 1);
    }
  }
  const agendaSheet = ss.getSheetByName(SHEET_NAMES.AGENDA);
  const agValues = agendaSheet.getDataRange().getValues();
  for (let j = agValues.length - 1; j >= 1; j--) {
    if (String(agValues[j][1]) === String(serieId) || verwijderdeIds.indexOf(String(agValues[j][0])) >= 0) {
      agendaSheet.deleteRow(j + 1);
    }
  }
  SpreadsheetApp.flush();
  return { ok: true };
}

function slaBloeddrukOp(entry) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.BLOEDDRUK);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const id = 'BD-' + Utilities.getUuid().slice(0, 8);
  const datum = entry.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const tijd = entry.tijd || Utilities.formatDate(nu, tz, 'HH:mm');
  const moment = String(entry.moment || 'Dialyse').trim();
  const systolisch = Number(entry.systolisch || 0);
  const diastolisch = Number(entry.diastolisch || 0);
  const pols = Number(entry.pols || 0);
  const notitie = String(entry.notitie || '').trim();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  sheet.appendRow([id, datum, tijd, moment, systolisch, diastolisch, pols, notitie, aangemaaktOp]);
  SpreadsheetApp.flush();
  return { id, datum, tijd, moment, systolisch, diastolisch, pols, notitie };
}

function bewerkBloeddruk(entry) {
  ensureSheetsExist();
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.BLOEDDRUK);
  const tz = Session.getScriptTimeZone() || 'Europe/Amsterdam';
  const nu = new Date();
  const aangemaaktOp = Utilities.formatDate(nu, tz, 'yyyy-MM-dd HH:mm:ss');

  const id = String(entry.id || '').trim();
  if (!id) throw new Error('Geen bloeddruk-ID opgegeven.');

  const values = sheet.getDataRange().getValues();
  let foundRowIdx = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === id) {
      foundRowIdx = i + 1;
      break;
    }
  }
  if (foundRowIdx === -1) throw new Error('Bloeddrukregel niet gevonden: ' + id);

  const datum = formatDateStr(entry.datum || values[foundRowIdx - 1][1], tz);
  const tijd = String(entry.tijd || '').trim();
  const moment = String(entry.moment || 'Dialyse').trim();
  const systolisch = Number(entry.systolisch || 0);
  const diastolisch = Number(entry.diastolisch || 0);
  const pols = Number(entry.pols || 0);
  const notitie = String(entry.notitie || '').trim();

  sheet.getRange(foundRowIdx, 1, 1, 9).setValues([[
    id, datum, tijd, moment, systolisch, diastolisch, pols, notitie, aangemaaktOp
  ]]);
  SpreadsheetApp.flush();
  return { id, datum, tijd, moment, systolisch, diastolisch, pols, notitie };
}

function verwijderBloeddruk(id) {
  const ss = getTargetSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.BLOEDDRUK);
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
