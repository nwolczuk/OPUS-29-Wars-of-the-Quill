/**
 * OPUS – Data validation system for Google Sheets:
 * Main sheet "Letter manifestations" and authority sheets:
 * People, Places, Political entities, Institutions,
 * including relation tables *_Forms.
 *
 * INSTALLATION:
 * 1. Open Google Sheets.
 * 2. Go to Extensions -> Apps Script.
 * 3. Replace the default Code.gs content with this script.
 * 4. Save and refresh the spreadsheet.
 * 5. A new menu "OPUS - Validation" will appear.
 * 6. On first execution Google will request authorization.
 *
 * OPERATION:
 * The script does not modify existing data or cell formatting.
 * It does not add colors, comments, or notes.
 *
 * The only output generated is the "Validation report" sheet,
 * which is created or overwritten during every execution and moved
 * to the last position in the spreadsheet.
 *
 * Each validation error contains:
 * - sheet name,
 * - row number,
 * - column number,
 * - column name taken from the header row,
 * - problem description,
 * - validation timestamp.
 *
 * If sheet names differ from those defined below in SHEETS,
 * update them only in this configuration object.
 */

const SHEETS = {
  LETTERS: 'Letter manifestations',
  PEOPLE: 'People',
  PLACES: 'Places',
  ENTITIES: 'Political entities',
  INSTITUTIONS: 'Institutions',
  PEOPLE_FORMS: 'People Forms',
  PLACES_FORMS: 'Places Forms',
  ENTITIES_FORMS: 'Political entities Forms',
  AGGREGATIONS: 'Letter aggregations',
  REPORT: 'Validation report'
};

// Main sheet column mapping.
// Column numbers correspond to the current spreadsheet structure.
// Update these values if columns are added or removed.
const LM_COL = {
  ID: 1,
  ENTRY_TYPE: 2,
  COLLECTION: 3,
  MEDIUM_TYPE: 4,
  DATE: 5,
  DATE_CERTAINTY: 6,
  DATE_AS_MARKED: 7,
  AUTHOR_NAME: 8,
  AUTHOR_ID: 9,
  AUTHOR_CERTAINTY: 11,
  RECIPIENT_NAME: 12,
  RECIPIENT_ID: 13,
  RECIPIENT_CERTAINTY: 15,
  ORIGIN_NAME: 16,
  ORIGIN_ID: 17,
  // Uwaga: od wersji z kolumnami origin_place_as_marked / destination_place_as_marked
  // (dodanymi 18 i 22) DEST_NAME/DEST_ID przesunely sie o 1 w prawo wzgledem
  // poprzedniego ukladu.
  DEST_NAME: 20,
  DEST_ID: 21,
  LANGUAGES: 24,
  PEOPLE_NAMES: 27,
  PEOPLE_IDS: 28,
  ENTITIES_NAMES: 29,
  ENTITIES_IDS: 30,
  PLACES_NAMES: 31,
  PLACES_IDS: 32,
  REPO_ID: 36,
  LETTER_URL: 40,
  TRANSCRIPTION: 41,
  SCAN: 42
};

// Authority sheet column mappings.
const PEOPLE_COL = {
  ID: 1, NAME: 2, WIKIDATA: 3, BIRTHDATE: 4, DEATHDATE: 5,
  BIRTHPLACE_ID: 6, DEATHPLACE_ID: 8
};
const PLACES_COL = {
  ID: 1, NAME: 2, WIKIDATA: 3, LAT: 4, LON: 5
};
const ENTITIES_COL = {
  ID: 1, NAME: 2, WIKIDATA: 3, START_DATE: 4, END_DATE: 5,
  FOUNDER_ID: 6, SUCCESSOR_ID: 8, OLD_PERSON_ID: 11
};
const INSTITUTIONS_COL = {
  ID: 1, NAME: 2, TYPE: 3, WIKIDATA: 4, LOCATION_ID: 5
};

const ALLOWED_LANGUAGES = ['English', 'Latin', 'Italian'];
const URL_REGEX = /^https?:\/\//i;
// Project date format:
// YYYY-MM-DD
// Month/day can be "00" when unknown,
// e.g. "1677-00-00".
// Validation checks only the format,
// not whether the date represents a real calendar date.
const DATE_REGEX = /^\d{4}-\d{2}-\d{2}$/;
const DATE_TEXT_REGEX = /^[\d\sA-Za-zĄąĆćĘꣲŁłŃńÓóŚśŹźŻż.,?~\/-]+$/;
const WIKIDATA_REGEX = /^https:\/\/www\.wikidata\.org\/wiki\/Q\d+$/;

// Plausible historical period for the project.
// Adjust if the project scope changes.
const PLAUSIBLE_YEAR_MIN = 1;
const PLAUSIBLE_YEAR_MAX = 2000;

// Used for adding column names into validation reports.
// Headers are cached during a single validation run.

let ACTIVE_SS = null;
let HEADER_CACHE = {};

// ---------------------------------------------------------------------------
// MENU
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('OPUS - Validation')
    .addItem('Run full validation', 'runFullValidation')
    .addToUi();
}

// ---------------------------------------------------------------------------
// FULL VALIDATION PROCESS
// ---------------------------------------------------------------------------

function runFullValidation() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ACTIVE_SS = ss;
  HEADER_CACHE = {};
  const errors = [];

  const peopleIds = getIdSet(ss, SHEETS.PEOPLE, 1);
  const placesIds = getIdSet(ss, SHEETS.PLACES, 1);
  const entityIds = getIdSet(ss, SHEETS.ENTITIES, 1);
  const institutionIds = getIdSet(ss, SHEETS.INSTITUTIONS, 1);

  // Validate main letter manifestation table.
  errors.push(...validateLetterManifestations(ss, peopleIds, placesIds, entityIds, institutionIds));

  // Validate authority tables.
  errors.push(...validateDictionaryIds(ss, SHEETS.PEOPLE));
  errors.push(...validateDictionaryIds(ss, SHEETS.PLACES));
  errors.push(...validateDictionaryIds(ss, SHEETS.ENTITIES));
  errors.push(...validateDictionaryIds(ss, SHEETS.INSTITUTIONS));

  errors.push(...validatePeopleDetails(ss, placesIds));
  errors.push(...validatePlacesDetails(ss));
  errors.push(...validateEntitiesDetails(ss, peopleIds));
  errors.push(...validateInstitutionsDetails(ss, placesIds));

  // Validate relation tables.
  errors.push(...validateFormsSheet(ss, SHEETS.PEOPLE_FORMS, peopleIds, SHEETS.PEOPLE, 2));
  errors.push(...validateFormsSheet(ss, SHEETS.PLACES_FORMS, placesIds, SHEETS.PLACES, 2));
  errors.push(...validateFormsSheet(ss, SHEETS.ENTITIES_FORMS, entityIds, SHEETS.ENTITIES, 2));

  writeReport(ss, errors);

  SpreadsheetApp.getUi().alert(
    errors.length === 0
      ? 'Validation completed - no errors found.'
      : 'Validation completed - ' + errors.length + ' issue(s) found. Details are available in "' + SHEETS.REPORT + '".'
  );
}

// ---------------------------------------------------------------------------
// MAIN SHEET: Letter manifestations
// ---------------------------------------------------------------------------

function validateLetterManifestations(ss, peopleIds, placesIds, entityIds, institutionIds) {
  const sheet = ss.getSheetByName(SHEETS.LETTERS);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const errors = [];
  const seenIds = {};

  data.forEach((row, i) => {
    const r = i + 2; // row number
    const id = row[LM_COL.ID - 1];

    if (!id || String(id).trim() === '') {
      errors.push(err(SHEETS.LETTERS, r, LM_COL.ID, 'Missing letter_manifestation_ID'));
    } else {
      if (seenIds[id]) {
        errors.push(err(SHEETS.LETTERS, r, LM_COL.ID, 'Duplicate ID (also found in row ' + seenIds[id] + ')'));
      }
      seenIds[id] = r;
    }

    // Check references to authority tables.
    checkPipeListReference(errors, SHEETS.LETTERS, r, row, LM_COL.AUTHOR_ID, peopleIds, 'author_ID', SHEETS.PEOPLE);
    checkPipeListReference(errors, SHEETS.LETTERS, r, row, LM_COL.RECIPIENT_ID, peopleIds, 'recipient_ID', SHEETS.PEOPLE);
    checkReference(errors, SHEETS.LETTERS, r, row, LM_COL.ORIGIN_ID, placesIds, 'origin_place_ID', SHEETS.PLACES);
    checkReference(errors, SHEETS.LETTERS, r, row, LM_COL.DEST_ID, placesIds, 'destination_place_ID', SHEETS.PLACES);
    checkReference(errors, SHEETS.LETTERS, r, row, LM_COL.REPO_ID, institutionIds, 'repository_ID', SHEETS.INSTITUTIONS);

    // Check consistency between names and IDs.
    checkPipeListReference(errors, SHEETS.LETTERS, r, row, LM_COL.PEOPLE_IDS, peopleIds, 'people_mentioned_IDs', SHEETS.PEOPLE);
    checkPipeListReference(errors, SHEETS.LETTERS, r, row, LM_COL.PLACES_IDS, placesIds, 'places_mentioned_IDs', SHEETS.PLACES);
    checkPipeListReference(errors, SHEETS.LETTERS, r, row, LM_COL.ENTITIES_IDS, entityIds, 'political_entities_mentioned_IDs', SHEETS.ENTITIES);

    checkPipeCountMatch(errors, SHEETS.LETTERS, r, row, LM_COL.PEOPLE_NAMES, LM_COL.PEOPLE_IDS, 'people_mentioned_names/IDs');
    checkPipeCountMatch(errors, SHEETS.LETTERS, r, row, LM_COL.PLACES_NAMES, LM_COL.PLACES_IDS, 'places_mentioned_names/IDs');
    checkPipeCountMatch(errors, SHEETS.LETTERS, r, row, LM_COL.ENTITIES_NAMES, LM_COL.ENTITIES_IDS, 'political_entities_mentioned_names/IDs');

    const dateVal = row[LM_COL.DATE - 1];
    if (dateVal && !isValidDateFormat(dateVal)) {
      errors.push(err(SHEETS.LETTERS, r, LM_COL.DATE, 'date_of_letter - expected format YYYY-MM-DD, found: ' + dateVal));
    }

    const lang = row[LM_COL.LANGUAGES - 1];
    if (lang && ALLOWED_LANGUAGES.indexOf(String(lang).trim()) === -1) {
      errors.push(err(SHEETS.LETTERS, r, LM_COL.LANGUAGES, 'languages - value outside controlled list: ' + lang));
    }

    // URL validation.
    checkUrl(errors, SHEETS.LETTERS, r, row, LM_COL.LETTER_URL, 'letter_url');
    checkUrl(errors, SHEETS.LETTERS, r, row, LM_COL.TRANSCRIPTION, 'transcription');
    checkUrl(errors, SHEETS.LETTERS, r, row, LM_COL.SCAN, 'scan');
  });

  return errors;
}

// ---------------------------------------------------------------------------
// AUTHORITY SHEETS: Common ID validation
// ---------------------------------------------------------------------------

function validateDictionaryIds(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const errors = [];
  const seen = {};

  ids.forEach((rowArr, i) => {
    const r = i + 2;
    const id = rowArr[0];

    if (!id || String(id).trim() === '') {
      errors.push(err(sheetName, r, 1, 'Missing authority ID'));
      return;
    }
    if (seen[id]) {
      errors.push(err(sheetName, r, 1, 'Duplicate ID (also found in row ' + seen[id] + ')'));
    }
    seen[id] = r;

    // Detect inconsistent formats such as place_01 instead of place_1.
    const m = String(id).match(/^([a-zA-Z]+_)0*(\d+)$/);
    if (m && String(id) !== (m[1] + m[2])) {
      errors.push(err(sheetName, r, 1, 'Suspicious ID format (leading zero?): ' + id + ' - expected ' + m[1] + m[2]));
    }
  });

  return errors;
}

// ---------------------------------------------------------------------------
// PEOPLE AUTHORITY TABLE VALIDATION
// ---------------------------------------------------------------------------

function validatePeopleDetails(ss, placesIds) {
  const sheet = ss.getSheetByName(SHEETS.PEOPLE);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const errors = [];

  data.forEach((row, i) => {
    const r = i + 2;
    const name = row[PEOPLE_COL.NAME - 1];
    if (!name || String(name).trim() === '') {
      errors.push(err(SHEETS.PEOPLE, r, PEOPLE_COL.NAME, 'Missing person_name'));
    }

    checkWikidataUrl(errors, SHEETS.PEOPLE, r, row, PEOPLE_COL.WIKIDATA);

    const birth = row[PEOPLE_COL.BIRTHDATE - 1];
    const death = row[PEOPLE_COL.DEATHDATE - 1];
    const birthYear = checkPlausibleYear(errors, SHEETS.PEOPLE, r, PEOPLE_COL.BIRTHDATE, birth, 'birthdate');
    const deathYear = checkPlausibleYear(errors, SHEETS.PEOPLE, r, PEOPLE_COL.DEATHDATE, death, 'deathdate');
    if (birthYear !== null && deathYear !== null && birthYear > deathYear) {
      errors.push(err(SHEETS.PEOPLE, r, PEOPLE_COL.DEATHDATE, 'deathdate (' + death + ') earlier than birthdate (' + birth + ')'));
    }

    checkReference(errors, SHEETS.PEOPLE, r, row, PEOPLE_COL.BIRTHPLACE_ID, placesIds, 'birthplace_id', SHEETS.PLACES);
    checkReference(errors, SHEETS.PEOPLE, r, row, PEOPLE_COL.DEATHPLACE_ID, placesIds, 'deathplace_id', SHEETS.PLACES);
  });

  return errors;
}

// ---------------------------------------------------------------------------
// PLACES AUTHORITY TABLE VALIDATION
// ---------------------------------------------------------------------------

function validatePlacesDetails(ss) {
  const sheet = ss.getSheetByName(SHEETS.PLACES);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const errors = [];

  data.forEach((row, i) => {
    const r = i + 2;
    const name = row[PLACES_COL.NAME - 1];
    if (!name || String(name).trim() === '') {
      errors.push(err(SHEETS.PLACES, r, PLACES_COL.NAME, 'Missing place_name'));
    }

    checkWikidataUrl(errors, SHEETS.PLACES, r, row, PLACES_COL.WIKIDATA);

    const lat = row[PLACES_COL.LAT - 1];
    const lon = row[PLACES_COL.LON - 1];
    if (lat !== '' && lat !== null && (isNaN(lat) || lat < -90 || lat > 90)) {
      errors.push(err(SHEETS.PLACES, r, PLACES_COL.LAT, 'Latitude outside valid range -90..90: ' + lat));
    }
    if (lon !== '' && lon !== null && (isNaN(lon) || lon < -180 || lon > 180)) {
      errors.push(err(SHEETS.PLACES, r, PLACES_COL.LON, 'Longitude outside valid range -180..180: ' + lon));
    }
  });

  return errors;
}

// ---------------------------------------------------------------------------
// POLITICAL ENTITIES AUTHORITY TABLE VALIDATION
// ---------------------------------------------------------------------------

function validateEntitiesDetails(ss, peopleIds) {
  const sheet = ss.getSheetByName(SHEETS.ENTITIES);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const errors = [];

  data.forEach((row, i) => {
    const r = i + 2;
    const name = row[ENTITIES_COL.NAME - 1];
    if (!name || String(name).trim() === '') {
      errors.push(err(SHEETS.ENTITIES, r, ENTITIES_COL.NAME, 'Missing entity_name'));
    }

    checkWikidataUrl(errors, SHEETS.ENTITIES, r, row, ENTITIES_COL.WIKIDATA);

    const start = row[ENTITIES_COL.START_DATE - 1];
    const end = row[ENTITIES_COL.END_DATE - 1];
    const startYear = checkPlausibleYear(errors, SHEETS.ENTITIES, r, ENTITIES_COL.START_DATE, start, 'start_date');
    const endYear = checkPlausibleYear(errors, SHEETS.ENTITIES, r, ENTITIES_COL.END_DATE, end, 'end_date');
    if (startYear !== null && endYear !== null && startYear > endYear) {
      errors.push(err(SHEETS.ENTITIES, r, ENTITIES_COL.END_DATE, 'end_date (' + end + ') earlier than start_date (' + start + ')'));
    }

    checkReference(errors, SHEETS.ENTITIES, r, row, ENTITIES_COL.FOUNDER_ID, peopleIds, 'founder_id', SHEETS.PEOPLE);
    checkReference(errors, SHEETS.ENTITIES, r, row, ENTITIES_COL.SUCCESSOR_ID, peopleIds, 'successor_id', SHEETS.PEOPLE);
    checkReference(errors, SHEETS.ENTITIES, r, row, ENTITIES_COL.OLD_PERSON_ID, peopleIds, 'old_person_ID', SHEETS.PEOPLE);
  });

  return errors;
}

// ---------------------------------------------------------------------------
// INSTITUTIONS AUTHORITY TABLE VALIDATION
// ---------------------------------------------------------------------------

function validateInstitutionsDetails(ss, placesIds) {
  const sheet = ss.getSheetByName(SHEETS.INSTITUTIONS);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const errors = [];

  data.forEach((row, i) => {
    const r = i + 2;
    const name = row[INSTITUTIONS_COL.NAME - 1];
    if (!name || String(name).trim() === '') {
      errors.push(err(SHEETS.INSTITUTIONS, r, INSTITUTIONS_COL.NAME, 'Missing institution_name'));
    }

    checkWikidataUrl(errors, SHEETS.INSTITUTIONS, r, row, INSTITUTIONS_COL.WIKIDATA);
    checkReference(errors, SHEETS.INSTITUTIONS, r, row, INSTITUTIONS_COL.LOCATION_ID, placesIds, 'location_ID', SHEETS.PLACES);
  });

  return errors;
}

// ---------------------------------------------------------------------------
// FORMS TABLES VALIDATION (People Forms / Places Forms / Political entities Forms)
// ---------------------------------------------------------------------------

function validateFormsSheet(ss, sheetName, targetIds, targetSheetName, idColIndex) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const letterIds = getIdSet(ss, SHEETS.LETTERS, 1);
  const data = sheet.getRange(2, 1, lastRow - 1, Math.max(idColIndex, 4)).getValues();
  const errors = [];

  data.forEach((row, i) => {
    const r = i + 2;
    const letterId = row[0];
    const targetId = row[idColIndex - 1];

    if (letterId && String(letterId).trim() !== '' && !letterIds.has(String(letterId).trim())) {
      errors.push(err(sheetName, r, 1, 'letter_manifestation_ID = "' + letterId + '" does not exist in ' + SHEETS.LETTERS));
    }
    if (targetId && String(targetId).trim() !== '' && !targetIds.has(String(targetId).trim())) {
      errors.push(err(sheetName, r, idColIndex, 'ID = "' + targetId + '" does not exist in ' + targetSheetName));
    }
  });

  return errors;
}

// ---------------------------------------------------------------------------
// HELPER FUNCTIONS
// ---------------------------------------------------------------------------

function getIdSet(ss, sheetName, col) {
  const sheet = ss.getSheetByName(sheetName);
  const set = new Set();
  if (!sheet) return set;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return set;
  const values = sheet.getRange(2, col, lastRow - 1, 1).getValues();
  values.forEach(r => {
    const v = r[0];
    if (v !== '' && v !== null) set.add(String(v).trim());
  });
  return set;
}

function checkReference(errors, sheetName, r, row, colIndex, idSet, label, targetSheetName) {
  const val = row[colIndex - 1];
  if (!val || String(val).trim() === '') return;
  if (!idSet.has(String(val).trim())) {
    errors.push(err(sheetName, r, colIndex, label + ' = "' + val + '" does not exist in ' + targetSheetName));
  }
}

function checkPipeListReference(errors, sheetName, r, row, colIndex, idSet, label, targetSheetName) {
  const val = row[colIndex - 1];
  if (!val || String(val).trim() === '') return;
  const parts = String(val).split('|').map(s => s.trim()).filter(s => s !== '');
  const missing = parts.filter(p => !idSet.has(p));
  if (missing.length > 0) {
    errors.push(err(sheetName, r, colIndex, label + ' contains IDs not found in ' + targetSheetName + ': ' + missing.join(', ')));
  }
}

function checkPipeCountMatch(errors, sheetName, r, row, namesCol, idsCol, label) {
  const namesVal = row[namesCol - 1];
  const idsVal = row[idsCol - 1];
  if ((!namesVal || String(namesVal).trim() === '') && (!idsVal || String(idsVal).trim() === '')) return;

  const countNames = String(namesVal || '').split('|').map(s => s.trim()).filter(s => s !== '').length;
  const countIds = String(idsVal || '').split('|').map(s => s.trim()).filter(s => s !== '').length;

  if (countNames !== countIds) {
    errors.push(err(sheetName, r, namesCol, label + ' - number mismatch (names: ' + countNames + ', IDs: ' + countIds + ')'));
  }
}

function checkUrl(errors, sheetName, r, row, colIndex, label) {
  const val = row[colIndex - 1];
  if (!val || String(val).trim() === '') return;
  if (!URL_REGEX.test(String(val).trim())) {
    errors.push(err(sheetName, r, colIndex, label + ' does not appear to be a valid URL: ' + val));
  }
}

function checkWikidataUrl(errors, sheetName, r, row, colIndex) {
  const val = row[colIndex - 1];
  if (!val || String(val).trim() === '') return;
  if (!WIKIDATA_REGEX.test(String(val).trim())) {
    errors.push(err(sheetName, r, colIndex, 'wikidata_url has unexpected format (expected https://www.wikidata.org/wiki/Q...): ' + val));
  }
}

function checkPlausibleYear(errors, sheetName, r, colIndex, value, label) {
  if (!value || String(value).trim() === '') return null;
  const s = String(value).trim();

  if (!/\d/.test(s)) {
    errors.push(err(sheetName, r, colIndex, label + ' - the value contains no digits: ' + s));
    return null;
  }

  if (!DATE_TEXT_REGEX.test(s)) {
    errors.push(err(sheetName, r, colIndex, label + ' - value contains invalid characters: ' + s));
    return null;
  }

  const fullYearMatch = s.match(/\b(\d{4})\b/);
  if (fullYearMatch) {
    const year = parseInt(fullYearMatch[1], 10);
    if (year < PLAUSIBLE_YEAR_MIN || year > PLAUSIBLE_YEAR_MAX) {
      errors.push(err(sheetName, r, colIndex, label + ' - rok ' + year + ' outside the likely range ' + PLAUSIBLE_YEAR_MIN + '-' + PLAUSIBLE_YEAR_MAX));
      return null;
    }
    return year;
  }

  // Krotszy zapis roku (2-3 cyfry) lub brak wyraznego roku - format
  // zaakceptowany, ale nie da sie z niego bezpiecznie wyciagnac liczby
  // do dalszego porownania chronologicznego.
  return null;
}

/**
 * Performs formal date format validation.
 * The project allows incomplete dates:
 * YYYY-00-00
 * where "00" means unknown month/day.
 * The function validates only the format.
 * It does not create a Date object or check
 * calendar correctness.
 */
function isValidDateFormat(value) {
  if (Object.prototype.toString.call(value) === '[object Date]') {
    // Native spreadsheet date values are accepted.
    return true;
  }
  const s = String(value).trim();
  return DATE_REGEX.test(s);
}

function err(sheetName, row, col, message) {
  return { sheet: sheetName, row: row, col: col, colName: getColumnName(sheetName, col), message: message };
}

/**
 * Returns the column header name from row 1.
 * Headers are loaded once per sheet and cached
 * during a single validation execution.
 */
function getColumnName(sheetName, colIndex) {
  if (!HEADER_CACHE[sheetName]) {
    const sheet = ACTIVE_SS ? ACTIVE_SS.getSheetByName(sheetName) : null;
    HEADER_CACHE[sheetName] = sheet
      ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      : [];
  }
  const headers = HEADER_CACHE[sheetName];
  const value = headers[colIndex - 1];
  return (value === undefined || value === null) ? '' : String(value);
}

// ---------------------------------------------------------------------------
// VALIDATION REPORT GENERATION
// ---------------------------------------------------------------------------

function writeReport(ss, errors) {
  let report = ss.getSheetByName(SHEETS.REPORT);
  if (!report) {
    report = ss.insertSheet(SHEETS.REPORT, ss.getNumSheets());
  } else {
    report.clearContents();
    report.clearFormats();
  }

  // Move report sheet to the last position.
  ss.setActiveSheet(report);
  ss.moveActiveSheet(ss.getNumSheets());

  const headerRow = ['Sheet', 'Row', 'Column number', 'Column name', 'Problem description', 'Validation date'];
  report.getRange(1, 1, 1, headerRow.length).setValues([headerRow]);
  report.getRange(1, 1, 1, headerRow.length).setFontWeight('bold');

  const now = new Date();
  if (errors.length > 0) {
    const rows = errors.map(e => [e.sheet, e.row, e.col, e.colName, e.message, now]);
    report.getRange(2, 1, rows.length, headerRow.length).setValues(rows);
  }
  report.autoResizeColumns(1, headerRow.length);
}
