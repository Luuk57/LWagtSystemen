/**
 * L. WAGT — VOLLEDIGE BACKEND (Code.gs)
 * Ondersteunt zowel Google Sheets Web-App (doGet HTML) als directe JSON-API (doPost voor GitHub Pages).
 */

const TABBLADEN = {
  AGENDA: 'Agenda',
  VOCHT: 'Vocht',
  VERVOER: 'Vervoer',
  VERVOER_OPTIES: 'VervoerOpties',
  VOEDING: 'Voeding',
  VOEDING_OPTIES: 'VoedingOpties',
  DIALYSE: 'Dialyse',
  VERPLEGING_OPTIES: 'VerplegingOpties',
  BLOEDDRUK: 'Bloeddruk',
  MEDICIJNEN: 'Medicijnen',
  MEDICATIE_INNAME: 'MedicatieInname',
  INSTELLINGEN: 'Instellingen'
};

const STANDAARD_MEDICATIE = [
  ['MED-01', 'Actief', 'Pantoprazol tablet msr', '40 mg', '1 stuk', 'Ontbijt', '1 x daags bij ontbijt'],
  ['MED-02', 'Actief', 'Bisoprolol tablet', '2,5 mg', '1 stuk', 'Ontbijt', '1 x daags'],
  ['MED-03', 'Actief', 'Amiodaron tablet', '200 mg', '1 stuk', 'Ontbijt', '1 x daags'],
  ['MED-04', 'Actief', 'FLUoxetine capsule', '20 mg', '1 stuk', 'Ontbijt', '1 x daags'],
  ['MED-05', 'Actief', 'Alfacalcidol capsule', '0,25 ug', '2 stuks', 'Ontbijt', '1 x daags 2 stuk (dosisreductie naar 2 tabl/dag)'],
  ['MED-06', 'Actief', 'Sacubitril/valsartan tablet', '24/26 mg', '1 stuk', 'Ontbijt + Avondeten', '2 x daags 1 stuk (ochtend en avond)'],
  ['MED-07', 'Actief', 'Beclometason/formoterol inhpr 120d next', '200/6 ug/do', '2 dosis', 'Ontbijt + Op bed', '2 x daags 2 dosis (ochtend en avond)'],
  ['MED-08', 'Actief', 'Sevelameer tablet (carbonaat)', '800 mg', '2 stuks', 'Ontbijt + Lunch + Avondeten', 'Bij maaltijden (zo nodig extra 1 à 2 tabl bij tussendoortjes)'],
  ['MED-09', 'Niet actief', 'Acenocoumarol tablet', '1 mg', 'Volgens schema', 'Ontbijt', '1 x daags volgens schema trombosedienst'],
  ['MED-10', 'Actief', 'Pramipexol tablet (0,088 mg base)', '0,125 mg', '1 stuk', 'Specifiek tijdstip', '1 x daags voor het slapen'],
  ['MED-11', 'Actief', 'Vitamine C (Dialyse medicatie)', '500 mg', '1 tablet', 'Ontbijt', 'Dialyse medicatie — 3x/week'],
  ['MED-12', 'Actief', 'Multivit HD (Dialyse medicatie)', 'Standaard', '1 capsule', 'Ontbijt', 'Dialyse medicatie — 3x/week'],
  ['MED-13', 'Actief', 'Aranesp (Dialyse medicatie)', '30 mcg', '1 injectie', 'Ontbijt', 'Dialyse medicatie — wekelijks (gewijzigd 19/08/26)'],
  ['MED-14', 'Actief', 'Venofer (Dialyse medicatie)', '100 mg', '1 toediening', 'Ontbijt', 'Dialyse medicatie — elke twee weken'],
  ['MED-15', 'Niet actief', 'Macrogol/elektrolyten poeder voor drank', '13,7 g', '1 sachet', 'Ontbijt', 'Zo nodig (dosering null in overzicht)'],
  ['MED-16', 'Actief', 'Diclofinac', '50 mg', '1 stuk', 'Ontbijt + Specifiek tijdstip', ''],
  ['MED-17', 'Actief', 'Paracetemol', '500 mg', '2 stuk', 'Ontbijt + Specifiek tijdstip', ''],
  ['MED-18', 'Actief', 'Eliquise', '2,5 mg', '1 stuk', 'Ontbijt + Avondeten', '']
];

function doGet(e) {
  initSheets();
  const action = e && e.parameter ? e.parameter.action : '';
  if (action) {
    return handleApiAction_(action, e.parameter);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('L. Wagt — Agenda, Vocht, Vervoer, Voeding, Dialyse & Medicatie')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  initSheets();
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';
    const payload = body.payload || {};
    return handleApiAction_(action, payload);
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function handleApiAction_(action, payload) {
  try {
    let data = null;
    if (action === 'getInitialData') data = getInitialData();
    else if (action === 'slaAfspraakOp') data = slaAfspraakOp(payload);
    else if (action === 'bewerkAfspraakReeks') data = bewerkAfspraakReeks(payload);
    else if (action === 'verwijderAfspraakReeks') data = verwijderAfspraakReeks(payload);
    else if (action === 'slaVochtOp') data = slaVochtOp(payload);
    else if (action === 'verwijderVocht') data = verwijderVocht(payload && payload.id);
    else if (action === 'slaRitOp') data = slaRitOp(payload);
    else if (action === 'bewerkRit') data = bewerkRit(payload);
    else if (action === 'verwijderRit') data = verwijderRit(payload && payload.id);
    else if (action === 'slaVoedingOp') data = slaVoedingOp(payload);
    else if (action === 'bewerkVoeding') data = bewerkVoeding(payload);
    else if (action === 'verwijderVoeding') data = verwijderVoeding(payload && payload.id);
    else if (action === 'slaDialyseOp') data = slaDialyseOp(payload);
    else if (action === 'bewerkDialyse') data = bewerkDialyse(payload);
    else if (action === 'verwijderDialyse') data = verwijderDialyse(payload && payload.id);
    else if (action === 'slaBloeddrukOp') data = slaBloeddrukOp(payload);
    else if (action === 'bewerkBloeddruk') data = bewerkBloeddruk(payload);
    else if (action === 'verwijderBloeddruk') data = verwijderBloeddruk(payload && payload.id);
    else if (action === 'slaMedicatieInnameOp') data = slaMedicatieInnameOp(payload);
    else if (action === 'verwijderMedicatieInname') data = verwijderMedicatieInname(payload && payload.id);
    else if (action === 'slaMedicijnOp') data = slaMedicijnOp(payload);
    else if (action === 'bewerkMedicijn') data = bewerkMedicijn(payload);
    else throw new Error('Onbekende actie: ' + action);

    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, TABBLADEN.AGENDA, [
    'ID', 'Datum', 'StartTijd', 'EindTijd', 'HeleDag', 'Titel', 'Categorie', 'Herhaling', 'SerieID', 'Notitie'
  ]);
  ensureSheet_(ss, TABBLADEN.VOCHT, [
    'ID', 'Datum', 'Tijd', 'Drankje', 'HoeveelheidMl'
  ]);
  ensureSheet_(ss, TABBLADEN.VERVOER, [
    'ID', 'Datum', 'Bedrijf', 'Vervoerder', 'Route', 'AfspraakTijd', 'StartTijd', 'StopTijd', 'Kenteken', 'Tussenstops', 'Herhaling', 'EindDatumHerhaling', 'SerieID'
  ]);
  const optSheet = ensureSheet_(ss, TABBLADEN.VERVOER_OPTIES, [
    'Type', 'Waarde'
  ]);
  if (optSheet.getLastRow() < 2) {
    optSheet.getRange(2, 1, 10, 2).setValues([
      ['Vervoerstype', 'Prive'],
      ['Vervoerstype', 'Comtax'],
      ['Vervoerstype', 'Bluecab'],
      ['Vervoerder', 'Luuk'],
      ['Vervoerder', 'Jenny'],
      ['Vervoerder', 'Taxi Chauffeur'],
      ['Route', 'Stadskanaal -> Emmen'],
      ['Route', 'Emmen -> Stadskanaal'],
      ['Route', 'Stadskanaal -> Ziekenhuis'],
      ['Route', 'Ziekenhuis -> Stadskanaal']
    ]);
  }
  const voedingSheet = ensureSheet_(ss, TABBLADEN.VOEDING, [
    'ID', 'Datum', 'Tijd', 'Maaltijd', 'Item1', 'Waarde1', 'Item2', 'Waarde2', 'Item3', 'Waarde3', 'Item4', 'Waarde4', 'TotaalWaarde', 'Notitie'
  ]);
  const vOptSheet = ensureSheet_(ss, TABBLADEN.VOEDING_OPTIES, [
    'Maaltijd', 'Item', 'LaatsteWaarde'
  ]);
  if (vOptSheet.getLastRow() < 2) {
    vOptSheet.getRange(2, 1, 6, 3).setValues([
      ['Ontbijt', 'Brood met kaas', 1],
      ['Ontbijt', 'Beschuit', 1],
      ['Lunch', 'Tosti ham/kaas', 1],
      ['Dinner', 'Aardappelen, groente & vlees', 1],
      ['Tussendoortje', 'Appel', 1],
      ['Tussendoortje', 'Yoghurt / Kwark', 1]
    ]);
  }
  ensureSheet_(ss, TABBLADEN.DIALYSE, [
    'ID', 'Datum', 'Status', 'DagNacht', 'AfspraakDatumTijd', 'StartDatumTijd', 'StopDatumTijd', 'DuurUurMin',
    'PreGewichtKg', 'DroogGewichtKg', 'PostGewichtKg', 'UfAdviesL', 'UfIngesteldL', 'UfWerkelijkL', 'GeschatGewichtKg',
    'Kant', 'Bed', 'Machine', 'Verpleging', 'Fragmin2500', 'Fragmin5000', 'ShuntflowMlMin', 'Epo', 'Venofer', 'ShuntflowMeting', 'Verslag', 'Herhaling', 'SerieID'
  ]);
  ensureSheet_(ss, TABBLADEN.VERPLEGING_OPTIES, [
    'Naam'
  ]);
  ensureSheet_(ss, TABBLADEN.BLOEDDRUK, [
    'ID', 'Datum', 'Tijd', 'Moment', 'Systolisch', 'Diastolisch', 'Pols', 'Notitie'
  ]);

  const medSheet = ensureSheet_(ss, TABBLADEN.MEDICIJNEN, [
    'ID', 'Status', 'Medicijn', 'Sterkte', 'Inname', 'Blokken', 'Opmerkingen'
  ]);
  if (medSheet.getLastRow() < 2) {
    medSheet.getRange(2, 1, STANDAARD_MEDICATIE.length, 7).setValues(STANDAARD_MEDICATIE);
  }
  ensureSheet_(ss, TABBLADEN.MEDICATIE_INNAME, [
    'ID', 'Datum', 'Tijd', 'Blok', 'MedicijnID', 'Medicijn', 'Sterkte', 'Inname'
  ]);

  const instSheet = ensureSheet_(ss, TABBLADEN.INSTELLINGEN, ['Sleutel', 'Waarde']);
  if (instSheet.getLastRow() < 2) {
    instSheet.getRange(2, 1, 2, 2).setValues([
      ['DaglimietVochtMl', 1000],
      ['DroogGewichtKg', 118.0]
    ]);
  }
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    const maxCols = sheet.getMaxColumns();
    if (maxCols < headers.length) {
      sheet.insertColumnsAfter(maxCols, headers.length - maxCols);
    }
    const existingHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    let needsHeaderFix = false;
    for (let i = 0; i < headers.length; i++) {
      if (String(existingHeaders[i] || '').trim() !== headers[i]) {
        needsHeaderFix = true;
        break;
      }
    }
    if (needsHeaderFix) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function getInitialData() {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';

  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);
  const agendaRows = agendaSheet.getLastRow() > 1
    ? agendaSheet.getRange(2, 1, agendaSheet.getLastRow() - 1, 10).getValues()
    : [];

  const afspraken = agendaRows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0]),
      datum: formatDateIso_(r[1], tz),
      startTijd: formatTimeStr_(r[2], tz),
      eindTijd: formatTimeStr_(r[3], tz),
      heleDag: r[4] === true || String(r[4]).toUpperCase() === 'TRUE' || String(r[4]).toLowerCase() === 'ja',
      titel: String(r[5] || ''),
      categorie: String(r[6] || 'Agenda / Algemeen'),
      herhaling: String(r[7] || 'Geen'),
      serieId: String(r[8] || ''),
      notitie: String(r[9] || '')
    }));

  const vochtSheet = ss.getSheetByName(TABBLADEN.VOCHT);
  const vochtRows = vochtSheet.getLastRow() > 1
    ? vochtSheet.getRange(2, 1, vochtSheet.getLastRow() - 1, 5).getValues()
    : [];

  const vochtEntries = vochtRows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0]),
      datum: formatDateIso_(r[1], tz),
      tijd: formatTimeStr_(r[2], tz),
      drankje: String(r[3] || ''),
      hoeveelheidMl: Number(r[4] || 0)
    }));

  const vervoerSheet = ss.getSheetByName(TABBLADEN.VERVOER);
  const vervoerRows = vervoerSheet.getLastRow() > 1
    ? vervoerSheet.getRange(2, 1, vervoerSheet.getLastRow() - 1, 13).getValues()
    : [];

  const ritten = vervoerRows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0]),
      datum: formatDateIso_(r[1], tz),
      bedrijf: String(r[2] || ''),
      vervoerder: String(r[3] || ''),
      route: String(r[4] || ''),
      afspraakTijd: formatTimeStr_(r[5], tz),
      startTijd: formatTimeStr_(r[6], tz),
      stopTijd: formatTimeStr_(r[7], tz),
      kenteken: String(r[8] || ''),
      tussenstops: String(r[9] || ''),
      herhaling: String(r[10] || 'Geen'),
      eindDatumHerhaling: formatDateIso_(r[11], tz),
      serieId: String(r[12] || '')
    }));

  const optSheet = ss.getSheetByName(TABBLADEN.VERVOER_OPTIES);
  const optRows = optSheet.getLastRow() > 1
    ? optSheet.getRange(2, 1, optSheet.getLastRow() - 1, 2).getValues()
    : [];

  const vervoerstypen = [];
  const vervoerders = [];
  const routes = [];
  optRows.forEach(r => {
    const t = String(r[0] || '').trim();
    const w = String(r[1] || '').trim();
    if (!w) return;
    if (t === 'Vervoerstype' && vervoerstypen.indexOf(w) === -1) vervoerstypen.push(w);
    if (t === 'Vervoerder' && vervoerders.indexOf(w) === -1) vervoerders.push(w);
    if (t === 'Route' && routes.indexOf(w) === -1) routes.push(w);
  });

  const voedingSheet = ss.getSheetByName(TABBLADEN.VOEDING);
  const voedingRows = voedingSheet.getLastRow() > 1
    ? voedingSheet.getRange(2, 1, voedingSheet.getLastRow() - 1, 14).getValues()
    : [];

  const voedingEntries = voedingRows
    .filter(r => r[1])
    .map(r => {
      const items = [
        { item: String(r[4] || ''), waarde: r[5] === '' ? '' : Number(r[5]) },
        { item: String(r[6] || ''), waarde: r[7] === '' ? '' : Number(r[7]) },
        { item: String(r[8] || ''), waarde: r[9] === '' ? '' : Number(r[9]) },
        { item: String(r[10] || ''), waarde: r[11] === '' ? '' : Number(r[11]) }
      ];
      return {
        id: String(r[0]),
        datum: formatDateIso_(r[1], tz),
        tijd: formatTimeStr_(r[2], tz),
        maaltijd: String(r[3] || 'Ontbijt'),
        items: items,
        totaalWaarde: Number(r[12] || 0),
        notitie: String(r[13] || '')
      };
    });

  const vOptSheet = ss.getSheetByName(TABBLADEN.VOEDING_OPTIES);
  const vOptRows = vOptSheet.getLastRow() > 1
    ? vOptSheet.getRange(2, 1, vOptSheet.getLastRow() - 1, 3).getValues()
    : [];

  const voedingOpties = vOptRows
    .filter(r => String(r[1] || '').trim() !== '')
    .map(r => ({
      maaltijd: String(r[0] || 'Ontbijt').trim(),
      item: String(r[1] || '').trim(),
      waarde: r[2] === '' ? 1 : Number(r[2])
    }));

  const dialyseSheet = ss.getSheetByName(TABBLADEN.DIALYSE);
  const dialyseRows = dialyseSheet.getLastRow() > 1
    ? dialyseSheet.getRange(2, 1, dialyseSheet.getLastRow() - 1, 28).getValues()
    : [];

  const dialyseSessies = dialyseRows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0]),
      datum: formatDateIso_(r[1], tz),
      status: String(r[2] || 'Open'),
      dagNacht: String(r[3] || 'Dag'),
      afspraakDatumTijd: formatDateTimeStr_(r[4], tz),
      startDatumTijd: formatDateTimeStr_(r[5], tz),
      stopDatumTijd: formatDateTimeStr_(r[6], tz),
      duurUurMin: String(r[7] || '00:00'),
      preGewichtKg: r[8] === '' ? '' : Number(r[8]),
      droogGewichtKg: r[9] === '' ? '' : Number(r[9]),
      postGewichtKg: r[10] === '' ? '' : Number(r[10]),
      ufAdviesL: r[11] === '' ? '' : Number(r[11]),
      ufIngesteldL: r[12] === '' ? '' : Number(r[12]),
      ufWerkelijkL: r[13] === '' ? '' : Number(r[13]),
      geschatGewichtKg: r[14] === '' ? '' : Number(r[14]),
      kant: String(r[15] || ''),
      bed: String(r[16] || ''),
      machine: String(r[17] || ''),
      verpleging: String(r[18] || ''),
      fragmin2500: Number(r[19] || 0),
      fragmin5000: Number(r[20] || 0),
      shuntflowMlMin: r[21] === '' ? '' : Number(r[21]),
      epo: r[22] === true || String(r[22]).toUpperCase() === 'TRUE' || String(r[22]).toLowerCase() === 'ja',
      venofer: r[23] === true || String(r[23]).toUpperCase() === 'TRUE' || String(r[23]).toLowerCase() === 'ja',
      shuntflowMeting: r[24] === true || String(r[24]).toUpperCase() === 'TRUE' || String(r[24]).toLowerCase() === 'ja',
      verslag: String(r[25] || ''),
      herhaling: String(r[26] || 'Geen'),
      serieId: String(r[27] || '')
    }));

  const verplSheet = ss.getSheetByName(TABBLADEN.VERPLEGING_OPTIES);
  const verplRows = verplSheet.getLastRow() > 1
    ? verplSheet.getRange(2, 1, verplSheet.getLastRow() - 1, 1).getValues()
    : [];
  const verplegingOpties = verplRows.map(r => String(r[0] || '').trim()).filter(Boolean);

  const bdSheet = ss.getSheetByName(TABBLADEN.BLOEDDRUK);
  const bdRows = bdSheet.getLastRow() > 1
    ? bdSheet.getRange(2, 1, bdSheet.getLastRow() - 1, 8).getValues()
    : [];
  const bloeddrukEntries = bdRows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0]),
      datum: formatDateIso_(r[1], tz),
      tijd: formatTimeStr_(r[2], tz),
      moment: String(r[3] || 'Voor dialyse'),
      systolisch: Number(r[4] || 0),
      diastolisch: Number(r[5] || 0),
      pols: Number(r[6] || 0),
      notitie: String(r[7] || '')
    }));

  const medSheet = ss.getSheetByName(TABBLADEN.MEDICIJNEN);
  const medRows = medSheet.getLastRow() > 1
    ? medSheet.getRange(2, 1, medSheet.getLastRow() - 1, 7).getValues()
    : [];
  const medicijnen = medRows
    .filter(r => String(r[2] || '').trim() !== '')
    .map(r => {
      const blokkenStr = String(r[5] || 'Ontbijt').trim();
      return {
        id: String(r[0] || ''),
        status: String(r[1] || 'Actief').trim(),
        medicijn: String(r[2] || '').trim(),
        sterkte: String(r[3] || '').trim(),
        inname: String(r[4] || '').trim(),
        blokken: blokkenStr,
        blokkenLijst: blokkenStr.split('+').map(s => s.trim()).filter(Boolean),
        opmerkingen: String(r[6] || '').trim()
      };
    });

  const medInnameSheet = ss.getSheetByName(TABBLADEN.MEDICATIE_INNAME);
  const medInnameRows = medInnameSheet.getLastRow() > 1
    ? medInnameSheet.getRange(2, 1, medInnameSheet.getLastRow() - 1, 8).getValues()
    : [];
  const medicatieInnames = medInnameRows
    .filter(r => r[1])
    .map(r => ({
      id: String(r[0] || ''),
      datum: formatDateIso_(r[1], tz),
      tijd: formatTimeStr_(r[2], tz),
      blok: String(r[3] || ''),
      medicijnId: String(r[4] || ''),
      medicijn: String(r[5] || ''),
      sterkte: String(r[6] || ''),
      inname: String(r[7] || '')
    }));

  const instSheet = ss.getSheetByName(TABBLADEN.INSTELLINGEN);
  let daglimiet = 1000;
  let droogGewicht = 118.0;
  if (instSheet.getLastRow() > 1) {
    const instVals = instSheet.getRange(2, 1, instSheet.getLastRow() - 1, 2).getValues();
    instVals.forEach(row => {
      if (row[0] === 'DaglimietVochtMl') daglimiet = Number(row[1]) || 1000;
      if (row[0] === 'DroogGewichtKg') droogGewicht = Number(row[1]) || 118.0;
    });
  }

  return {
    vandaag: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    afspraken: afspraken,
    vochtEntries: vochtEntries,
    ritten: ritten,
    vervoerOpties: {
      vervoerstypen: vervoerstypen,
      vervoerders: vervoerders,
      routes: routes
    },
    voedingEntries: voedingEntries,
    voedingOpties: voedingOpties,
    dialyseSessies: dialyseSessies,
    verplegingOpties: verplegingOpties,
    bloeddrukEntries: bloeddrukEntries,
    medicijnen: medicijnen,
    medicatieInnames: medicatieInnames,
    daglimietVochtMl: daglimiet,
    droogGewichtKg: droogGewicht
  };
}

function slaMedicatieInnameOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.MEDICATIE_INNAME);
  const nu = new Date();
  const datum = payload.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const tijd = payload.tijd || Utilities.formatDate(nu, tz, 'HH:mm');
  const blok = String(payload.blok || 'Ontbijt');
  const items = Array.isArray(payload.items) ? payload.items : [];
  if (!items.length) return { ok: true, aantal: 0 };

  const rows = items.map((m, idx) => [
    'MI-' + Date.now() + '-' + idx,
    datum,
    tijd,
    blok,
    String(m.id || ''),
    String(m.medicijn || ''),
    String(m.sterkte || ''),
    String(m.inname || '')
  ]);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
  return { ok: true, aantal: rows.length };
}

function verwijderMedicatieInname(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABBLADEN.MEDICATIE_INNAME);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return { ok: true };
    }
  }
  return { ok: false };
}

function slaMedicijnOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABBLADEN.MEDICIJNEN);
  const id = String(payload.id || ('MED-' + Date.now()));
  sheet.appendRow([
    id,
    String(payload.status || 'Actief'),
    String(payload.medicijn || ''),
    String(payload.sterkte || ''),
    String(payload.inname || '1 stuk'),
    String(payload.blokken || 'Ontbijt'),
    String(payload.opmerkingen || '')
  ]);
  return { ok: true, id: id };
}

function bewerkMedicijn(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABBLADEN.MEDICIJNEN);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(payload.id)) {
      sheet.getRange(i + 2, 1, 1, 7).setValues([[
        String(payload.id),
        String(payload.status || 'Actief'),
        String(payload.medicijn || ''),
        String(payload.sterkte || ''),
        String(payload.inname || ''),
        String(payload.blokken || ''),
        String(payload.opmerkingen || '')
      ]]);
      return { ok: true };
    }
  }
  return { ok: false };
}

function slaAfspraakOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABBLADEN.AGENDA);

  const startDatum = parseIsoDate_(payload.datum);
  const herhaling = payload.herhaling || 'Geen';
  const eindDatum = payload.totDatum
    ? parseIsoDate_(payload.totDatum)
    : new Date(startDatum.getFullYear() + 1, startDatum.getMonth(), startDatum.getDate());

  const serieId = 'SER-' + Date.now();
  const datums = genereerHerhalingsDatums_(startDatum, eindDatum, herhaling);

  const rows = datums.map((d, idx) => [
    'AG-' + Date.now() + '-' + idx,
    Utilities.formatDate(d, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'),
    payload.heleDag ? '' : (payload.startTijd || ''),
    payload.heleDag ? '' : (payload.eindTijd || ''),
    Boolean(payload.heleDag),
    payload.titel || 'Afspraak',
    payload.categorie || 'Agenda / Algemeen',
    herhaling,
    serieId,
    payload.notitie || ''
  ]);

  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 10).setValues(rows);
  }
  return { ok: true, aantalRegels: rows.length };
}

function bewerkAfspraakReeks(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.AGENDA);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false, bijgewerkt: 0 };

  const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const bereik = payload.bereik || 'deze';
  const targetId = String(payload.id || '');
  const serieId = String(payload.serieId || '');
  const ankerDatum = String(payload.oorspronkelijkeDatum || payload.datum || '');
  const heleDag = Boolean(payload.heleDag);
  const startTijd = heleDag ? '' : (payload.startTijd || '');
  const eindTijd = heleDag ? '' : (payload.eindTijd || '');
  const titel = payload.titel || 'Afspraak';
  const categorie = payload.categorie || 'Agenda / Algemeen';
  const notitie = payload.notitie || '';

  let bijgewerkt = 0;
  for (let i = 0; i < values.length; i++) {
    const rowId = String(values[i][0] || '');
    const rowDatum = formatDateIso_(values[i][1], tz);
    const rowSerie = String(values[i][8] || '');

    let match = false;
    if (bereik === 'deze') {
      match = (rowId === targetId);
    } else if (bereik === 'volgende') {
      match = serieId ? (rowSerie === serieId && rowDatum >= ankerDatum) : (rowId === targetId);
    } else if (bereik === 'alle') {
      match = serieId ? (rowSerie === serieId) : (rowId === targetId);
    }

    if (match) {
      if (bereik === 'deze' && payload.datum) {
        values[i][1] = payload.datum;
      }
      values[i][2] = startTijd;
      values[i][3] = eindTijd;
      values[i][4] = heleDag;
      values[i][5] = titel;
      values[i][6] = categorie;
      values[i][9] = notitie;
      bijgewerkt++;
    }
  }

  if (bijgewerkt > 0) {
    sheet.getRange(2, 1, values.length, 10).setValues(values);
  }
  return { ok: true, bijgewerkt: bijgewerkt };
}

function verwijderAfspraakReeks(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.AGENDA);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false, verwijderd: 0 };

  const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const bereik = payload.bereik || 'deze';
  const targetId = String(payload.id || '');
  const serieId = String(payload.serieId || '');
  const ankerDatum = String(payload.datum || '');

  let verwijderd = 0;
  for (let i = values.length - 1; i >= 0; i--) {
    const rowId = String(values[i][0] || '');
    const rowDatum = formatDateIso_(values[i][1], tz);
    const rowSerie = String(values[i][8] || '');

    let match = false;
    if (bereik === 'deze') {
      match = (rowId === targetId);
    } else if (bereik === 'volgende') {
      match = serieId ? (rowSerie === serieId && rowDatum >= ankerDatum) : (rowId === targetId);
    } else if (bereik === 'alle') {
      match = serieId ? (rowSerie === serieId) : (rowId === targetId);
    }

    if (match) {
      sheet.deleteRow(i + 2);
      verwijderd++;
    }
  }
  return { ok: true, verwijderd: verwijderd };
}

function slaVochtOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.VOCHT);
  const nu = new Date();
  const datum = payload.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd');
  const tijd = payload.tijd || Utilities.formatDate(nu, tz, 'HH:mm');
  const drankje = payload.drankje || 'Water';
  const ml = Number(payload.hoeveelheidMl || 0);

  const id = 'VO-' + Date.now();
  sheet.appendRow([id, datum, tijd, drankje, ml]);
  syncVochtAgendaRegel_(ss, tz, datum);
  return { ok: true, id: id };
}

function verwijderVocht(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.VOCHT);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };

  const rows = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]) === String(id)) {
      const datum = formatDateIso_(rows[i][1], tz);
      sheet.deleteRow(i + 2);
      if (datum) syncVochtAgendaRegel_(ss, tz, datum);
      return { ok: true };
    }
  }
  return { ok: false };
}

function syncVochtAgendaRegel_(ss, tz, datum) {
  const vochtSheet = ss.getSheetByName(TABBLADEN.VOCHT);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);
  const instSheet = ss.getSheetByName(TABBLADEN.INSTELLINGEN);

  let daglimiet = 1000;
  if (instSheet && instSheet.getLastRow() > 1) {
    const instVals = instSheet.getRange(2, 1, instSheet.getLastRow() - 1, 2).getValues();
    instVals.forEach(r => {
      if (r[0] === 'DaglimietVochtMl') daglimiet = Number(r[1]) || 1000;
    });
  }

  let totaalMl = 0;
  if (vochtSheet.getLastRow() > 1) {
    const vRows = vochtSheet.getRange(2, 1, vochtSheet.getLastRow() - 1, 5).getValues();
    vRows.forEach(r => {
      if (formatDateIso_(r[1], tz) === datum) {
        totaalMl += Number(r[4] || 0);
      }
    });
  }

  const pct = Math.round((totaalMl / daglimiet) * 100);
  const titel = 'Vocht (' + totaalMl + '/' + daglimiet + ' ml • ' + pct + '%)';

  const aLast = agendaSheet.getLastRow();
  if (aLast > 1) {
    const aRows = agendaSheet.getRange(2, 1, aLast - 1, 10).getValues();
    for (let i = aRows.length - 1; i >= 0; i--) {
      if (formatDateIso_(aRows[i][1], tz) === datum && String(aRows[i][6]) === 'Vocht') {
        if (totaalMl <= 0) {
          agendaSheet.deleteRow(i + 2);
        } else {
          agendaSheet.getRange(i + 2, 6).setValue(titel);
        }
        return;
      }
    }
  }

  if (totaalMl > 0) {
    agendaSheet.appendRow([
      'AG-VO-' + datum,
      datum,
      '',
      '',
      true,
      titel,
      'Vocht',
      'Geen',
      '',
      'Automatisch bijgewerkt vanuit Vocht'
    ]);
  }
}

function slaRitOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const vervoerSheet = ss.getSheetByName(TABBLADEN.VERVOER);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);

  const bedrijf = String(payload.bedrijf || 'Prive').trim();
  const vervoerder = String(payload.vervoerder || 'Luuk').trim();
  const route = String(payload.route || '').trim();
  const afspraakTijd = String(payload.afspraakTijd || '').trim();
  const startTijd = String(payload.startTijd || '').trim();
  const stopTijd = String(payload.stopTijd || '').trim();
  const kenteken = String(payload.kenteken || '').toUpperCase().trim();
  const tussenstops = String(payload.tussenstops || '').trim();
  const herhaling = String(payload.herhaling || 'Geen').trim();

  slaZelflerendeVervoerOptieOp_(ss, 'Vervoerstype', bedrijf);
  slaZelflerendeVervoerOptieOp_(ss, 'Vervoerder', vervoerder);
  if (route) slaZelflerendeVervoerOptieOp_(ss, 'Route', route);

  const startDatum = parseIsoDate_(payload.datum || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'));
  const eindDatum = payload.eindDatumHerhaling
    ? parseIsoDate_(payload.eindDatumHerhaling)
    : new Date(startDatum.getFullYear() + 1, startDatum.getMonth(), startDatum.getDate());
  const eindDatumStr = (herhaling !== 'Geen' && payload.eindDatumHerhaling)
    ? Utilities.formatDate(eindDatum, tz, 'yyyy-MM-dd')
    : '';

  const serieId = 'VR-SER-' + Date.now();
  const datums = genereerHerhalingsDatums_(startDatum, eindDatum, herhaling);

  const vervoerRows = [];
  const agendaRows = [];

  datums.forEach((d, idx) => {
    const datumStr = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    const ritId = 'VR-' + Date.now() + '-' + idx;

    vervoerRows.push([
      ritId,
      datumStr,
      bedrijf,
      vervoerder,
      route,
      afspraakTijd,
      startTijd,
      stopTijd,
      kenteken,
      tussenstops,
      herhaling,
      eindDatumStr,
      serieId
    ]);

    const agendaStart = afspraakTijd || startTijd;
    const agendaEind = stopTijd || '';
    const heleDag = !agendaStart;
    const agendaTitel = 'Vervoer: ' + bedrijf + ' (' + vervoerder + ')' + (route ? ' • ' + route : '');
    const agendaNotitie = [
      afspraakTijd ? 'Afspraak: ' + afspraakTijd : '',
      startTijd ? 'Start: ' + startTijd : '',
      stopTijd ? 'Stop: ' + stopTijd : '',
      kenteken ? 'Kenteken: ' + kenteken : '',
      tussenstops ? 'Opmerking: ' + tussenstops : ''
    ].filter(Boolean).join(' | ');

    agendaRows.push([
      'AG-' + ritId,
      datumStr,
      heleDag ? '' : agendaStart,
      heleDag ? '' : agendaEind,
      heleDag,
      agendaTitel,
      'Vervoer',
      herhaling,
      serieId,
      agendaNotitie
    ]);
  });

  if (vervoerRows.length > 0) {
    vervoerSheet.getRange(vervoerSheet.getLastRow() + 1, 1, vervoerRows.length, 13).setValues(vervoerRows);
  }
  if (agendaRows.length > 0) {
    agendaSheet.getRange(agendaSheet.getLastRow() + 1, 1, agendaRows.length, 10).setValues(agendaRows);
  }

  return { ok: true, aantalRitten: vervoerRows.length };
}

function bewerkRit(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const vervoerSheet = ss.getSheetByName(TABBLADEN.VERVOER);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);

  const ritId = String(payload.id || '').trim();
  if (!ritId) return { ok: false, error: 'Geen rit-ID opgegeven' };

  const datumStr = String(payload.datum || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')).trim();
  const bedrijf = String(payload.bedrijf || 'Prive').trim();
  const vervoerder = String(payload.vervoerder || 'Luuk').trim();
  const route = String(payload.route || '').trim();
  const afspraakTijd = String(payload.afspraakTijd || '').trim();
  const startTijd = String(payload.startTijd || '').trim();
  const stopTijd = String(payload.stopTijd || '').trim();
  const kenteken = String(payload.kenteken || '').toUpperCase().trim();
  const tussenstops = String(payload.tussenstops || '').trim();
  const herhaling = String(payload.herhaling || 'Geen').trim();
  const eindDatumStr = String(payload.eindDatumHerhaling || '').trim();
  const serieId = String(payload.serieId || '').trim();

  slaZelflerendeVervoerOptieOp_(ss, 'Vervoerstype', bedrijf);
  slaZelflerendeVervoerOptieOp_(ss, 'Vervoerder', vervoerder);
  if (route) slaZelflerendeVervoerOptieOp_(ss, 'Route', route);

  const vLast = vervoerSheet.getLastRow();
  let bijgewerkt = false;
  if (vLast > 1) {
    const vIds = vervoerSheet.getRange(2, 1, vLast - 1, 1).getValues();
    for (let i = 0; i < vIds.length; i++) {
      if (String(vIds[i][0]) === ritId) {
        vervoerSheet.getRange(i + 2, 1, 1, 13).setValues([[
          ritId,
          datumStr,
          bedrijf,
          vervoerder,
          route,
          afspraakTijd,
          startTijd,
          stopTijd,
          kenteken,
          tussenstops,
          herhaling,
          eindDatumStr,
          serieId
        ]]);
        bijgewerkt = true;
        break;
      }
    }
  }

  const agendaId = 'AG-' + ritId;
  const agendaStart = afspraakTijd || startTijd;
  const agendaEind = stopTijd || '';
  const heleDag = !agendaStart;
  const agendaTitel = 'Vervoer: ' + bedrijf + ' (' + vervoerder + ')' + (route ? ' • ' + route : '');
  const agendaNotitie = [
    afspraakTijd ? 'Afspraak: ' + afspraakTijd : '',
    startTijd ? 'Start: ' + startTijd : '',
    stopTijd ? 'Stop: ' + stopTijd : '',
    kenteken ? 'Kenteken: ' + kenteken : '',
    tussenstops ? 'Opmerking: ' + tussenstops : ''
  ].filter(Boolean).join(' | ');

  const aLast = agendaSheet.getLastRow();
  let agendaBijgewerkt = false;
  if (aLast > 1) {
    const aIds = agendaSheet.getRange(2, 1, aLast - 1, 1).getValues();
    for (let j = 0; j < aIds.length; j++) {
      if (String(aIds[j][0]) === agendaId) {
        agendaSheet.getRange(j + 2, 1, 1, 10).setValues([[
          agendaId,
          datumStr,
          heleDag ? '' : agendaStart,
          heleDag ? '' : agendaEind,
          heleDag,
          agendaTitel,
          'Vervoer',
          herhaling,
          serieId,
          agendaNotitie
        ]]);
        agendaBijgewerkt = true;
        break;
      }
    }
  }

  if (!agendaBijgewerkt && bijgewerkt) {
    agendaSheet.appendRow([
      agendaId,
      datumStr,
      heleDag ? '' : agendaStart,
      heleDag ? '' : agendaEind,
      heleDag,
      agendaTitel,
      'Vervoer',
      herhaling,
      serieId,
      agendaNotitie
    ]);
  }

  return { ok: bijgewerkt };
}

function slaZelflerendeVervoerOptieOp_(ss, type, waarde) {
  if (!waarde) return;
  const optSheet = ss.getSheetByName(TABBLADEN.VERVOER_OPTIES);
  const lastRow = optSheet.getLastRow();
  if (lastRow > 1) {
    const rows = optSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    const bestaat = rows.some(r =>
      String(r[0]).trim() === type && String(r[1]).trim().toLowerCase() === waarde.toLowerCase()
    );
    if (bestaat) return;
  }
  optSheet.appendRow([type, waarde]);
}

function verwijderRit(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const vervoerSheet = ss.getSheetByName(TABBLADEN.VERVOER);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);

  const vLast = vervoerSheet.getLastRow();
  if (vLast > 1) {
    const ids = vervoerSheet.getRange(2, 1, vLast - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === String(id)) {
        vervoerSheet.deleteRow(i + 2);
        break;
      }
    }
  }

  const agendaId = 'AG-' + String(id);
  const aLast = agendaSheet.getLastRow();
  if (aLast > 1) {
    const aIds = agendaSheet.getRange(2, 1, aLast - 1, 1).getValues();
    for (let j = aIds.length - 1; j >= 0; j--) {
      if (String(aIds[j][0]) === agendaId) {
        agendaSheet.deleteRow(j + 2);
        break;
      }
    }
  }

  return { ok: true };
}

function slaVoedingOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.VOEDING);
  const nu = new Date();

  const datum = String(payload.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd')).trim();
  const tijd = String(payload.tijd || Utilities.formatDate(nu, tz, 'HH:mm')).trim();
  const maaltijd = String(payload.maaltijd || 'Ontbijt').trim();
  const notitie = String(payload.notitie || '').trim();
  const items = Array.isArray(payload.items) ? payload.items : [];

  const slots = [];
  let totaal = 0;
  for (let i = 0; i < 4; i++) {
    const it = items[i] || {};
    const naam = String(it.item || '').trim();
    const rawW = it.waarde;
    const numW = (rawW === '' || rawW === undefined || rawW === null) ? '' : Number(rawW);
    const cleanW = (numW === '' || isNaN(numW)) ? '' : numW;
    if (cleanW !== '') totaal += cleanW;
    slots.push({ item: naam, waarde: cleanW });
    if (naam) {
      slaZelflerendeVoedingOptieOp_(ss, maaltijd, naam, cleanW === '' ? 1 : cleanW);
    }
  }

  const id = 'VD-' + Date.now();
  sheet.appendRow([
    id,
    datum,
    tijd,
    maaltijd,
    slots[0].item, slots[0].waarde,
    slots[1].item, slots[1].waarde,
    slots[2].item, slots[2].waarde,
    slots[3].item, slots[3].waarde,
    Math.round(totaal * 100) / 100,
    notitie
  ]);

  syncVoedingAgendaRegel_(ss, tz, datum);
  return { ok: true, id: id };
}

function bewerkVoeding(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.VOEDING);
  const id = String(payload.id || '').trim();
  if (!id) return { ok: false, error: 'Geen voeding-ID opgegeven' };

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };

  const datum = String(payload.datum || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')).trim();
  const tijd = String(payload.tijd || '').trim();
  const maaltijd = String(payload.maaltijd || 'Ontbijt').trim();
  const notitie = String(payload.notitie || '').trim();
  const items = Array.isArray(payload.items) ? payload.items : [];

  const slots = [];
  let totaal = 0;
  for (let i = 0; i < 4; i++) {
    const it = items[i] || {};
    const naam = String(it.item || '').trim();
    const rawW = it.waarde;
    const numW = (rawW === '' || rawW === undefined || rawW === null) ? '' : Number(rawW);
    const cleanW = (numW === '' || isNaN(numW)) ? '' : numW;
    if (cleanW !== '') totaal += cleanW;
    slots.push({ item: naam, waarde: cleanW });
    if (naam) {
      slaZelflerendeVoedingOptieOp_(ss, maaltijd, naam, cleanW === '' ? 1 : cleanW);
    }
  }

  const rows = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  for (let r = 0; r < rows.length; r++) {
    if (String(rows[r][0]) === id) {
      const oudeDatum = formatDateIso_(rows[r][1], tz);
      sheet.getRange(r + 2, 1, 1, 14).setValues([[
        id,
        datum,
        tijd,
        maaltijd,
        slots[0].item, slots[0].waarde,
        slots[1].item, slots[1].waarde,
        slots[2].item, slots[2].waarde,
        slots[3].item, slots[3].waarde,
        Math.round(totaal * 100) / 100,
        notitie
      ]]);
      if (oudeDatum && oudeDatum !== datum) syncVoedingAgendaRegel_(ss, tz, oudeDatum);
      syncVoedingAgendaRegel_(ss, tz, datum);
      return { ok: true };
    }
  }
  return { ok: false };
}

function verwijderVoeding(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.VOEDING);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };

  const rows = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]) === String(id)) {
      const datum = formatDateIso_(rows[i][1], tz);
      sheet.deleteRow(i + 2);
      if (datum) syncVoedingAgendaRegel_(ss, tz, datum);
      return { ok: true };
    }
  }
  return { ok: false };
}

function slaZelflerendeVoedingOptieOp_(ss, maaltijd, item, waarde) {
  if (!item) return;
  const optSheet = ss.getSheetByName(TABBLADEN.VOEDING_OPTIES);
  const lastRow = optSheet.getLastRow();
  if (lastRow > 1) {
    const rows = optSheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][1]).trim().toLowerCase() === item.toLowerCase()) {
        optSheet.getRange(i + 2, 1, 1, 3).setValues([[maaltijd, item, waarde]]);
        return;
      }
    }
  }
  optSheet.appendRow([maaltijd, item, waarde]);
}

function syncVoedingAgendaRegel_(ss, tz, datum) {
  const voedingSheet = ss.getSheetByName(TABBLADEN.VOEDING);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);

  let aantalRegels = 0;
  let totaalWaarde = 0;
  const momenten = [];

  if (voedingSheet.getLastRow() > 1) {
    const vRows = voedingSheet.getRange(2, 1, voedingSheet.getLastRow() - 1, 14).getValues();
    vRows.forEach(r => {
      if (formatDateIso_(r[1], tz) === datum) {
        aantalRegels++;
        totaalWaarde += Number(r[12] || 0);
        const m = String(r[3] || '').trim();
        if (m && momenten.indexOf(m) === -1) momenten.push(m);
      }
    });
  }

  const afgerond = Math.round(totaalWaarde * 10) / 10;
  const titel = 'Voeding (' + aantalRegels + 'x • totaal ' + afgerond + ')';
  const notitie = momenten.length ? ('Momenten: ' + momenten.join(', ')) : '';

  const aLast = agendaSheet.getLastRow();
  if (aLast > 1) {
    const aRows = agendaSheet.getRange(2, 1, aLast - 1, 10).getValues();
    for (let i = aRows.length - 1; i >= 0; i--) {
      if (formatDateIso_(aRows[i][1], tz) === datum && String(aRows[i][6]) === 'Voeding') {
        if (aantalRegels <= 0) {
          agendaSheet.deleteRow(i + 2);
        } else {
          agendaSheet.getRange(i + 2, 6).setValue(titel);
          agendaSheet.getRange(i + 2, 10).setValue(notitie);
        }
        return;
      }
    }
  }

  if (aantalRegels > 0) {
    agendaSheet.appendRow([
      'AG-VD-' + datum,
      datum,
      '',
      '',
      true,
      titel,
      'Voeding',
      'Geen',
      '',
      notitie
    ]);
  }
}

function slaDialyseOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.DIALYSE);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);

  const verpleging = String(payload.verpleging || '').trim();
  if (verpleging) {
    verpleging.split(',').map(s => s.trim()).filter(Boolean).forEach(naam => {
      slaZelflerendeVerplegingOp_(ss, naam);
    });
  }

  if (payload.droogGewichtKg !== '' && payload.droogGewichtKg !== undefined && !isNaN(Number(payload.droogGewichtKg))) {
    const instSheet = ss.getSheetByName(TABBLADEN.INSTELLINGEN);
    if (instSheet && instSheet.getLastRow() > 1) {
      const iVals = instSheet.getRange(2, 1, instSheet.getLastRow() - 1, 2).getValues();
      for (let k = 0; k < iVals.length; k++) {
        if (iVals[k][0] === 'DroogGewichtKg') {
          instSheet.getRange(k + 2, 2).setValue(Number(payload.droogGewichtKg));
          break;
        }
      }
    }
  }

  const afsDtStr = String(payload.afspraakDatumTijd || '').trim();
  const startDtStr = String(payload.startDatumTijd || '').trim();
  const stopDtStr = String(payload.stopDatumTijd || '').trim();
  const basisDt = afsDtStr || startDtStr;
  const basisDatumStr = (basisDt && basisDt.length >= 10)
    ? basisDt.slice(0, 10)
    : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const herhaling = String(payload.herhaling || 'Geen').trim();
  const startDatumObj = parseIsoDate_(basisDatumStr);
  const eindDatumObj = payload.eindDatumHerhaling
    ? parseIsoDate_(payload.eindDatumHerhaling)
    : new Date(startDatumObj.getFullYear() + 1, startDatumObj.getMonth(), startDatumObj.getDate());

  const serieId = 'DL-SER-' + Date.now();
  const datums = genereerHerhalingsDatums_(startDatumObj, eindDatumObj, herhaling);

  const dialyseRows = [];
  const agendaRows = [];

  datums.forEach((dObj, idx) => {
    const datumStr = Utilities.formatDate(dObj, tz, 'yyyy-MM-dd');
    const id = 'DL-' + Date.now() + '-' + idx;
    const isEerste = (idx === 0);

    const afsDag = afsDtStr ? (datumStr + 'T' + afsDtStr.slice(11, 16)) : '';
    const startDag = startDtStr ? (datumStr + 'T' + startDtStr.slice(11, 16)) : '';
    const stopDag = stopDtStr ? (datumStr + 'T' + stopDtStr.slice(11, 16)) : '';

    dialyseRows.push([
      id,
      datumStr,
      isEerste ? String(payload.status || 'Open') : 'Open',
      String(payload.dagNacht || 'Dag'),
      afsDag,
      startDag,
      stopDag,
      String(payload.duurUurMin || '00:00'),
      isEerste && payload.preGewichtKg !== '' ? Number(payload.preGewichtKg) : '',
      payload.droogGewichtKg !== '' ? Number(payload.droogGewichtKg) : '',
      isEerste && payload.postGewichtKg !== '' ? Number(payload.postGewichtKg) : '',
      isEerste && payload.ufAdviesL !== '' ? Number(payload.ufAdviesL) : '',
      isEerste && payload.ufIngesteldL !== '' ? Number(payload.ufIngesteldL) : '',
      isEerste && payload.ufWerkelijkL !== '' ? Number(payload.ufWerkelijkL) : '',
      isEerste && payload.geschatGewichtKg !== '' ? Number(payload.geschatGewichtKg) : '',
      String(payload.kant || ''),
      String(payload.bed || ''),
      String(payload.machine || ''),
      verpleging,
      Number(payload.fragmin2500 || 0),
      Number(payload.fragmin5000 || 0),
      payload.shuntflowMlMin !== '' ? Number(payload.shuntflowMlMin) : '',
      Boolean(payload.epo),
      Boolean(payload.venofer),
      Boolean(payload.shuntflowMeting),
      isEerste ? String(payload.verslag || '') : '',
      herhaling,
      serieId
    ]);

    const agStart = (afsDag && afsDag.length >= 16) ? afsDag.slice(11, 16) : ((startDag && startDag.length >= 16) ? startDag.slice(11, 16) : '');
    const agStop = (stopDag && stopDag.length >= 16) ? stopDag.slice(11, 16) : '';
    const heleDag = !agStart;
    const titel = 'Dialyse (' + (isEerste ? (payload.status || 'Open') : 'Open') + ')';

    agendaRows.push([
      'AG-' + id,
      datumStr,
      heleDag ? '' : agStart,
      heleDag ? '' : agStop,
      heleDag,
      titel,
      'Dialyse Bloeddruk',
      herhaling,
      serieId,
      isEerste ? String(payload.verslag || '') : ''
    ]);
  });

  if (dialyseRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, dialyseRows.length, 28).setValues(dialyseRows);
  }
  if (agendaRows.length > 0) {
    agendaSheet.getRange(agendaSheet.getLastRow() + 1, 1, agendaRows.length, 10).setValues(agendaRows);
  }

  return { ok: true, aantalSessies: dialyseRows.length };
}

function bewerkDialyse(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.DIALYSE);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);
  const id = String(payload.id || '').trim();
  if (!id) return { ok: false };

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };

  const verpleging = String(payload.verpleging || '').trim();
  if (verpleging) {
    verpleging.split(',').map(s => s.trim()).filter(Boolean).forEach(naam => {
      slaZelflerendeVerplegingOp_(ss, naam);
    });
  }

  const datumStr = String(payload.datum || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')).trim();
  const rows = sheet.getRange(2, 1, lastRow - 1, 28).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      sheet.getRange(i + 2, 1, 1, 28).setValues([[
        id,
        datumStr,
        String(payload.status || 'Open'),
        String(payload.dagNacht || 'Dag'),
        String(payload.afspraakDatumTijd || ''),
        String(payload.startDatumTijd || ''),
        String(payload.stopDatumTijd || ''),
        String(payload.duurUurMin || '00:00'),
        payload.preGewichtKg !== '' && payload.preGewichtKg !== undefined ? Number(payload.preGewichtKg) : '',
        payload.droogGewichtKg !== '' && payload.droogGewichtKg !== undefined ? Number(payload.droogGewichtKg) : '',
        payload.postGewichtKg !== '' && payload.postGewichtKg !== undefined ? Number(payload.postGewichtKg) : '',
        payload.ufAdviesL !== '' && payload.ufAdviesL !== undefined ? Number(payload.ufAdviesL) : '',
        payload.ufIngesteldL !== '' && payload.ufIngesteldL !== undefined ? Number(payload.ufIngesteldL) : '',
        payload.ufWerkelijkL !== '' && payload.ufWerkelijkL !== undefined ? Number(payload.ufWerkelijkL) : '',
        payload.geschatGewichtKg !== '' && payload.geschatGewichtKg !== undefined ? Number(payload.geschatGewichtKg) : '',
        String(payload.kant || ''),
        String(payload.bed || ''),
        String(payload.machine || ''),
        verpleging,
        Number(payload.fragmin2500 || 0),
        Number(payload.fragmin5000 || 0),
        payload.shuntflowMlMin !== '' && payload.shuntflowMlMin !== undefined ? Number(payload.shuntflowMlMin) : '',
        Boolean(payload.epo),
        Boolean(payload.venofer),
        Boolean(payload.shuntflowMeting),
        String(payload.verslag || ''),
        String(payload.herhaling || 'Geen'),
        String(payload.serieId || '')
      ]]);

      const agId = 'AG-' + id;
      const aLast = agendaSheet.getLastRow();
      if (aLast > 1) {
        const aIds = agendaSheet.getRange(2, 1, aLast - 1, 1).getValues();
        for (let j = 0; j < aIds.length; j++) {
          if (String(aIds[j][0]) === agId) {
            agendaSheet.getRange(j + 2, 2).setValue(datumStr);
            agendaSheet.getRange(j + 2, 6).setValue('Dialyse (' + (payload.status || 'Open') + ')');
            agendaSheet.getRange(j + 2, 10).setValue(String(payload.verslag || ''));
            break;
          }
        }
      }
      return { ok: true };
    }
  }
  return { ok: false };
}

function verwijderDialyse(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABBLADEN.DIALYSE);
  const agendaSheet = ss.getSheetByName(TABBLADEN.AGENDA);

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === String(id)) {
        sheet.deleteRow(i + 2);
        break;
      }
    }
  }
  const agId = 'AG-' + String(id);
  const aLast = agendaSheet.getLastRow();
  if (aLast > 1) {
    const aIds = agendaSheet.getRange(2, 1, aLast - 1, 1).getValues();
    for (let j = aIds.length - 1; j >= 0; j--) {
      if (String(aIds[j][0]) === agId) {
        agendaSheet.deleteRow(j + 2);
        break;
      }
    }
  }
  return { ok: true };
}

function slaZelflerendeVerplegingOp_(ss, naam) {
  if (!naam) return;
  const sheet = ss.getSheetByName(TABBLADEN.VERPLEGING_OPTIES);
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    const bestaat = rows.some(r => String(r[0]).trim().toLowerCase() === naam.toLowerCase());
    if (bestaat) return;
  }
  sheet.appendRow([naam]);
}

function slaBloeddrukOp(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.BLOEDDRUK);
  const nu = new Date();

  const datum = String(payload.datum || Utilities.formatDate(nu, tz, 'yyyy-MM-dd')).trim();
  const tijd = String(payload.tijd || Utilities.formatDate(nu, tz, 'HH:mm')).trim();
  const moment = String(payload.moment || 'Voor dialyse').trim();
  const sys = Number(payload.systolisch || 0);
  const dia = Number(payload.diastolisch || 0);
  const pols = Number(payload.pols || 0);
  const notitie = String(payload.notitie || '').trim();

  const id = 'BD-' + Date.now();
  sheet.appendRow([id, datum, tijd, moment, sys, dia, pols, notitie]);
  return { ok: true, id: id };
}

function bewerkBloeddruk(payload) {
  initSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Europe/Amsterdam';
  const sheet = ss.getSheetByName(TABBLADEN.BLOEDDRUK);
  const id = String(payload.id || '').trim();
  if (!id) return { ok: false };

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) {
      sheet.getRange(i + 2, 1, 1, 8).setValues([[
        id,
        String(payload.datum || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')).trim(),
        String(payload.tijd || '').trim(),
        String(payload.moment || 'Voor dialyse').trim(),
        Number(payload.systolisch || 0),
        Number(payload.diastolisch || 0),
        Number(payload.pols || 0),
        String(payload.notitie || '').trim()
      ]]);
      return { ok: true };
    }
  }
  return { ok: false };
}

function verwijderBloeddruk(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABBLADEN.BLOEDDRUK);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return { ok: true };
    }
  }
  return { ok: false };
}

function parseIsoDate_(isoStr) {
  if (!isoStr) return new Date();
  const p = String(isoStr).split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0);
}

function formatDateIso_(val, tz) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(s);
  return isNaN(d) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

function formatTimeStr_(val, tz) {
  if (val === '' || val === null || val === undefined) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) return ('0' + m[1]).slice(-2) + ':' + m[2];
  return s;
}

function formatDateTimeStr_(val, tz) {
  if (val === '' || val === null || val === undefined) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val)) {
    return Utilities.formatDate(val, tz, "yyyy-MM-dd'T'HH:mm");
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})[T ](\d{1,2}):(\d{2})/);
  if (m) return m[1] + 'T' + ('0' + m[2]).slice(-2) + ':' + m[3];
  return s;
}

function genereerHerhalingsDatums_(startDate, endDate, herhaling) {
  const res = [];
  const cur = new Date(startDate.getTime());
  const maxDagen = 370;
  let teller = 0;

  if (herhaling === 'Geen') return [new Date(startDate.getTime())];

  while (cur <= endDate && teller < maxDagen) {
    const dagVanWeek = cur.getDay();
    let toevoegen = false;

    if (herhaling === 'Elke dag') toevoegen = true;
    else if (herhaling === 'Om de dag') toevoegen = (teller % 2 === 0);
    else if (herhaling === 'Ma-Wo-Vrij') toevoegen = (dagVanWeek === 1 || dagVanWeek === 3 || dagVanWeek === 5);
    else if (herhaling === 'Di-Do-Za') toevoegen = (dagVanWeek === 2 || dagVanWeek === 4 || dagVanWeek === 6);
    else if (herhaling === 'Wekelijks') toevoegen = (dagVanWeek === startDate.getDay());
    else if (herhaling === 'Maandelijks') toevoegen = (cur.getDate() === startDate.getDate());
    else if (herhaling === 'Jaarlijks') toevoegen = (cur.getDate() === startDate.getDate() && cur.getMonth() === startDate.getMonth());

    if (toevoegen) res.push(new Date(cur.getTime()));
    cur.setDate(cur.getDate() + 1);
    teller++;
  }
  return res.length ? res : [new Date(startDate.getTime())];
}