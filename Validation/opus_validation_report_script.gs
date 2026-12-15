/**
 * OPUS – Google Sheets data validation report (revised for OPUS_data_model).
 * Install in Extensions > Apps Script, save and reload the spreadsheet.
 * Menu: OPUS - Validation > Run full validation.
 * Only the Validation report sheet is created/overwritten; source sheets are read-only.
 * Header row = 1. Column numbers in the report are 1-based.
 * STRUCTURE: schema problem; WARNING: incomplete or ambiguous data; otherwise error.
 * Exclusions below apply ONLY to Letter manifestations, not authority tables.
 */
const SHEETS = {
  LETTERS: 'Letter manifestations', PEOPLE: 'People', PLACES: 'Places',
  ENTITIES: 'Political entities', INSTITUTIONS: 'Institutions',
  PEOPLE_FORMS: 'People Forms', PLACES_FORMS: 'Places Forms',
  ENTITIES_FORMS: 'Political entities Forms', AGGREGATIONS: 'Letter aggregations',
  REPORT: 'Validation report'
};
const LM_EXCLUDED = [
  'keywords_manual', 'keywords_aggregated', 'repository_name', 'repository_ID',
  'shelfmark', 'shelfmark_for_original', 'print_information', 'letter_url',
  'transcription', 'scan', 'notes', 'date_of_letter_OLD', 'is_completed',
  'project_person', 'is_checked', 'Ready for EMLO'
];
const ALLOWED_LANGUAGES = ['English', 'Latin', 'Italian'];
const ALLOWED_CERTAINTY = ['inferred', 'approximate', 'uncertain', 'certain'];
const ALLOWED_DOCUMENT_TYPES = ['manuscript', 'print', 'digital'];
// Keep the original authority-table year bounds. Letter dates use calendar checks.
const PLAUSIBLE_YEAR_MIN = 1, PLAUSIBLE_YEAR_MAX = 2000;
const WIKIDATA_REGEX = /^https:\/\/www\.wikidata\.org\/wiki\/Q\d+$/;
const DATE_TEXT_REGEX = /^[\p{L}\p{M}\d\s.,?~\/–—-]+$/u;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('OPUS - Validation')
    .addItem('Run full validation', 'runFullValidation').addToUi();
}
function runFullValidation() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const result = collectValidationIssues(ss);
  writeReport(ss, result);
  SpreadsheetApp.getUi().alert(result.length === 0
    ? 'Validation completed - no issues found.'
    : 'Validation completed - ' + result.length + ' issue(s) found. See "' + SHEETS.REPORT + '".');
}

// Read each source sheet once. Resolve columns from the actual header row.
function collectValidationIssues(ss) {
  const issues = [];
  const tables = {};
  Object.keys(SHEETS).filter(k => k !== 'REPORT').forEach(k => {
    tables[k] = readTable(ss, SHEETS[k], issues);
  });
  const lm = tables.LETTERS;
  const people = tables.PEOPLE, places = tables.PLACES, entities = tables.ENTITIES;
  const institutions = tables.INSTITUTIONS;
  const letterId = column(lm, 'letter_manifestation_ID');
  const personId = column(people, 'person_ID');
  const placeId = column(places, 'place_ID');
  const entityId = column(entities, 'political_entity_ID');
  const institutionId = column(institutions, 'institution_ID');
  const letterIds = idSet(lm, letterId), peopleIds = idSet(people, personId);
  const placesIds = idSet(places, placeId), entityIds = idSet(entities, entityId);
  const institutionIds = idSet(institutions, institutionId);
  // Authors/recipients may be individuals or collective agents. If any target
  // dictionary is unavailable, skip this composite check, not the other rules.
  const agentIds = [peopleIds, entityIds, institutionIds].every(s => s !== null)
    ? new Set([...peopleIds, ...entityIds, ...institutionIds]) : null;

  validateLetters(lm, letterId, agentIds, peopleIds, placesIds, entityIds);
  validateAuthority(people, personId, 'person_name', 'wikidata_url');
  validateAuthority(places, placeId, 'place_name', 'wikidata_url');
  validateAuthority(entities, entityId, 'entity_name', 'wikidata_url');
  validateAuthority(institutions, institutionId, 'institution_name', 'wikidata_url');
  validatePeople(people, placesIds);
  validatePlaces(places);
  validateEntities(entities, peopleIds);
  validateInstitutions(institutions, placesIds);
  validateForms(tables.PEOPLE_FORMS, 'person_ID', letterIds, peopleIds, SHEETS.PEOPLE);
  validateForms(tables.PLACES_FORMS, 'place_ID', letterIds, placesIds, SHEETS.PLACES);
  validateForms(tables.ENTITIES_FORMS, 'political_entity_ID', letterIds, entityIds, SHEETS.ENTITIES);
  validateAggregations(tables.AGGREGATIONS, letterIds);
  return issues;
}

function norm(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function headerKey(v) { return norm(v).toLowerCase(); }
function present(v) { return norm(v) !== ''; }
function readTable(ss, name, issues) {
  const sheet = ss.getSheetByName(name);
  const t = {name, headers: [], rows: [], index: new Map(), resolved: new Map(), issues, available: false};
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) {
    addIssue(t, 1, null, 'STRUCTURE: ' + (!sheet ? 'Required sheet missing' : 'Sheet has no header row'));
    return t;
  }
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  t.available = true;
  t.headers = values[0];
  t.rows = values.slice(1);
  t.headers.forEach((v, i) => {
    const key = headerKey(v);
    if (!key) return;
    if (!t.index.has(key)) t.index.set(key, []);
    t.index.get(key).push(i);
  });
  return t;
}
function addIssue(t, r, c, message, expectedHeader) {
  t.issues.push({sheet: t.name, row: r, col: c === null ? '' : c + 1,
    colName: c === null ? (expectedHeader || '') : norm(t.headers[c]), message});
}
function column(t, name) {
  if (!t.available) return null;
  const key = headerKey(name);
  if (t.resolved.has(key)) return t.resolved.get(key);
  const hits = t.index.get(key) || [];
  let c = null;
  if (hits.length === 1) c = hits[0];
  else if (hits.length === 0) addIssue(t, 1, null, 'STRUCTURE: Required header missing: ' + name, name);
  else if (t.name === SHEETS.LETTERS && key === 'document_type' && hits.length === 2 && hits[0] === 1 && hits[1] === 3) {
    // Legacy OPUS layout: B = entry type, D = medium type.
    c = 3;
  } else {
    addIssue(t, 1, hits[0], 'STRUCTURE: Ambiguous header ' + name + ' at columns ' + hits.map(i => i + 1).join(', ') + '; dependent checks skipped.');
  }
  t.resolved.set(key, c);
  return c;
}
function value(row, c) { return c === null ? '' : row[c]; }
function activeRows(t, fn, excluded) {
  const ignored = new Set((excluded || []).map(headerKey));
  t.rows.forEach((row, i) => {
    // Ignore empty rows and formulas returning empty strings. In the main
    // table, workflow fields alone do not turn an otherwise empty row into a record.
    if (!row.some((v, c) => !ignored.has(headerKey(t.headers[c])) && present(v))) return;
    fn(row, i + 2);
  });
}
function idSet(t, c) {
  if (!t.available || c === null) return null;
  return new Set(t.rows.map(row => norm(value(row, c))).filter(Boolean));
}
function checkUniqueId(t, row, r, c, seen, label, checkLeadingZeros) {
  if (c === null) return;
  const id = norm(value(row, c));
  if (!id) { addIssue(t, r, c, 'Missing ' + label); return; }
  if (seen.has(id)) addIssue(t, r, c, 'Duplicate ID (also found in row ' + seen.get(id) + ')');
  else seen.set(id, r);
  if (checkLeadingZeros && /^[A-Za-z]+_0+\d+$/.test(id)) {
    addIssue(t, r, c, 'Suspicious ID format (leading zero): ' + id);
  }
}
function parts(v) { return norm(v).split('|').map(s => s.trim()).filter(Boolean); }
function checkReference(t, row, r, c, target, targetName, multi) {
  if (c === null || !present(value(row, c))) return;
  const raw = norm(value(row, c));
  const ids = multi ? parts(raw) : [raw];
  if (multi && raw.split('|').some(x => !x.trim())) addIssue(t, r, c, 'Empty item in pipe-separated ID list');
  if (target === null) return;
  const missing = [...new Set(ids.filter(id => !target.has(id)))];
  if (missing.length) addIssue(t, r, c, 'ID(s) not found in ' + targetName + ': ' + missing.join(', '));
}
function checkPair(t, row, r, nc, ic) {
  if (nc === null || ic === null) return;
  const names = parts(value(row, nc)), ids = parts(value(row, ic));
  if (names.length !== ids.length) addIssue(t, r, nc,
    'WARNING: Name/ID count mismatch (names: ' + names.length + ', IDs: ' + ids.length + ')');
}
function checkControlled(t, row, r, c, allowed, multi) {
  if (c === null || !present(value(row, c))) return;
  const raw = norm(value(row, c));
  const vals = multi ? parts(raw) : [raw];
  if (multi && raw.split('|').some(x => !x.trim())) addIssue(t, r, c, 'Empty item in pipe-separated list');
  const bad = vals.filter(v => !allowed.includes(v));
  if (bad.length) addIssue(t, r, c, 'Value(s) outside controlled list: ' + bad.join(', '));
}
function isDate(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function validLetterDate(v) {
  if (isDate(v)) return Number.isFinite(v.getTime()) && v.getFullYear() >= 1;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(norm(v));
  if (!m) return false;
  const y = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
  if (y < 1 || month > 12 || day > 31) return false;
  if (month === 0) return day === 0;
  if (day === 0) return true;
  const leap = y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0);
  return day <= [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1];
}
function validateLetters(t, id, agents, people, places, entities) {
  if (!t.available) return;
  const date = column(t, 'date_of_letter'), lang = column(t, 'languages');
  const medium = column(t, 'document_type');
  const certs = ['date_of_letter_certainty','author_certainty','recipient_certainty',
    'origin_place_certainty','destination_place_certainty'].map(h => column(t, h));
  const relations = [
    ['author_name','author_ID',agents,'People / Political entities / Institutions',true],
    ['recipient_name','recipient_ID',agents,'People / Political entities / Institutions',true],
    ['origin_place_name','origin_place_ID',places,SHEETS.PLACES,false],
    ['destination_place_name','destination_place_ID',places,SHEETS.PLACES,false],
    ['people_mentioned_names','people_mentioned_IDs',people,SHEETS.PEOPLE,true],
    ['political_entities_mentioned_names','political_entities_mentioned_IDs',entities,SHEETS.ENTITIES,true],
    ['places_mentioned_names','places_mentioned_IDs',places,SHEETS.PLACES,true]
  ].map(a => [column(t,a[0]),column(t,a[1]),a[2],a[3],a[4]]);
  const seen = new Map();
  activeRows(t, (row,r) => {
    checkUniqueId(t,row,r,id,seen,'letter_manifestation_ID',false);
    relations.forEach(([nc,ic,target,name,multi]) => {
      checkReference(t,row,r,ic,target,name,multi);
      checkPair(t,row,r,nc,ic);
    });
    const d = value(row,date);
    if (date !== null && present(d) && !validLetterDate(d)) {
      addIssue(t,r,date,'Invalid date_of_letter; expected YYYY-MM-DD (00 for unknown month/day): ' + norm(d));
    }
    checkControlled(t,row,r,lang,ALLOWED_LANGUAGES,true);
    checkControlled(t,row,r,medium,ALLOWED_DOCUMENT_TYPES,false);
    certs.forEach(c => checkControlled(t,row,r,c,ALLOWED_CERTAINTY,false));
  }, LM_EXCLUDED);
}

function validateAuthority(t, id, nameHeader, wikidataHeader) {
  if (!t.available) return;
  const name = column(t,nameHeader), wiki = column(t,wikidataHeader), seen = new Map();
  activeRows(t,(row,r) => {
    checkUniqueId(t,row,r,id,seen,'authority ID',true);
    if (name !== null && !present(value(row,name))) addIssue(t,r,name,'Missing ' + nameHeader);
    if (wiki !== null && present(value(row,wiki)) && !WIKIDATA_REGEX.test(norm(value(row,wiki))))
      addIssue(t,r,wiki,'wikidata_url has unexpected format (expected https://www.wikidata.org/wiki/Q...)');
  });
}
function plausibleYear(t,row,r,c) {
  const v = value(row,c);
  if (c === null || !present(v)) return null;
  const s = norm(v);
  let y = null;
  if (isDate(v)) {
    if (!Number.isFinite(v.getTime())) { addIssue(t,r,c,'Invalid date'); return null; }
    y = v.getFullYear();
  } else {
    if (!/\d/.test(s) || !DATE_TEXT_REGEX.test(s)) { addIssue(t,r,c,'Unexpected date text: ' + s); return null; }
    const years = s.match(/\b\d{4}\b/g) || [];
    // Do not infer one year for ambiguous ranges or uncertain dates.
    if (years.length === 1) y = Number(years[0]);
    else if (years.length > 1) {
      years.forEach(x => { if (+x < PLAUSIBLE_YEAR_MIN || +x > PLAUSIBLE_YEAR_MAX) addIssue(t,r,c,'Year outside plausible range: ' + x); });
    }
  }
  if (y !== null && (y < PLAUSIBLE_YEAR_MIN || y > PLAUSIBLE_YEAR_MAX)) {
    addIssue(t,r,c,'Year outside plausible range ' + PLAUSIBLE_YEAR_MIN + '–' + PLAUSIBLE_YEAR_MAX + ': ' + y);
    return null;
  }
  return y;
}
function checkChronology(t,row,r,a,b) {
  const start = plausibleYear(t,row,r,a), end = plausibleYear(t,row,r,b);
  if (start !== null && end !== null && start > end) addIssue(t,r,b,'End/death year earlier than start/birth year');
}
function validatePeople(t, places) {
  if (!t.available) return;
  const birth = column(t,'birthdate'), death = column(t,'deathdate');
  const bp = column(t,'birthplace_id'), dp = column(t,'deathplace_id');
  activeRows(t,(row,r) => {
    checkChronology(t,row,r,birth,death);
    checkReference(t,row,r,bp,places,SHEETS.PLACES,false);
    checkReference(t,row,r,dp,places,SHEETS.PLACES,false);
  });
}
function validatePlaces(t) {
  if (!t.available) return;
  const lat = column(t,'latitude'), lon = column(t,'longitude');
  activeRows(t,(row,r) => {
    [[lat,90,'Latitude'],[lon,180,'Longitude']].forEach(([c,max,label]) => {
      const v = value(row,c);
      if (c !== null && present(v) && (typeof v === 'boolean' || !Number.isFinite(Number(norm(v))) || Math.abs(Number(norm(v))) > max))
        addIssue(t,r,c,label + ' outside valid range -' + max + '..' + max + ': ' + norm(v));
    });
  });
}
function validateEntities(t, people) {
  if (!t.available) return;
  const start = column(t,'start_date'), end = column(t,'end_date');
  const refs = ['founder_id','successor_id','old_person_ID'].map(h => column(t,h));
  activeRows(t,(row,r) => {
    checkChronology(t,row,r,start,end);
    refs.forEach(c => checkReference(t,row,r,c,people,SHEETS.PEOPLE,false));
  });
}
function validateInstitutions(t, places) {
  if (!t.available) return;
  const c = column(t,'location_ID');
  activeRows(t,(row,r) => checkReference(t,row,r,c,places,SHEETS.PLACES,false));
}
function validateForms(t, targetHeader, letters, target, targetName) {
  if (!t.available) return;
  const lc = column(t,'letter_manifestation_ID'), tc = column(t,targetHeader);
  activeRows(t,(row,r) => {
    if (lc !== null && !present(value(row,lc))) addIssue(t,r,lc,'WARNING: Missing letter_manifestation_ID');
    if (tc !== null && !present(value(row,tc))) addIssue(t,r,tc,'WARNING: Missing ' + targetHeader);
    checkReference(t,row,r,lc,letters,SHEETS.LETTERS,false);
    checkReference(t,row,r,tc,target,targetName,false);
  });
}
function validateAggregations(t, letters) {
  if (!t.available) return;
  const ac = column(t,'letter_aggregation_id'), lc = column(t,'letter_manifestation_ID');
  const seen = new Map();
  activeRows(t,(row,r) => {
    const a = norm(value(row,ac)), l = norm(value(row,lc));
    if (ac !== null && !a) addIssue(t,r,ac,'Missing letter_aggregation_id');
    if (lc !== null && !l) addIssue(t,r,lc,'Missing letter_manifestation_ID');
    checkReference(t,row,r,lc,letters,SHEETS.LETTERS,false);
    if (ac !== null && lc !== null && a && l) {
      const key = JSON.stringify([a,l]);
      if (seen.has(key)) addIssue(t,r,lc,'Duplicate aggregation/manifestation pair (also found in row ' + seen.get(key) + ')');
      else seen.set(key,r);
    }
  });
}

function writeReport(ss, issues) {
  let report = ss.getSheetByName(SHEETS.REPORT);
  if (!report) report = ss.insertSheet(SHEETS.REPORT);
  // Expand before writing; Google Sheets new sheets often start with 1000 rows.
  const requiredRows = issues.length + 1, requiredCols = 6;
  if (report.getMaxRows() < requiredRows) report.insertRowsAfter(report.getMaxRows(),requiredRows-report.getMaxRows());
  if (report.getMaxColumns() < requiredCols) report.insertColumnsAfter(report.getMaxColumns(),requiredCols-report.getMaxColumns());
  report.clearContents();
  report.clearFormats();
  const headers = ['Sheet','Row','Column number','Column name','Problem description','Validation date'];
  const now = new Date();
  // Escape strings beginning with '=' so source-derived text cannot become a formula.
  const safe = v => typeof v === 'string' && v.startsWith('=') ? "'" + v : v;
  const rows = [headers].concat(issues.map(e => [e.sheet,e.row,e.col,e.colName,e.message,now].map(safe)));
  // Batch writes for large reports.
  for (let i=0;i<rows.length;i+=5000) {
    const chunk = rows.slice(i,i+5000);
    report.getRange(i+1,1,chunk.length,requiredCols).setValues(chunk);
  }
  report.getRange(1,1,1,requiredCols).setFontWeight('bold');
  report.setFrozenRows(1);
  report.autoResizeColumns(1,requiredCols);
  if (issues.length) report.getRange(2,6,issues.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  ss.setActiveSheet(report);
  ss.moveActiveSheet(ss.getNumSheets());
}
