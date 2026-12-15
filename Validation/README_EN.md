# OPUS – Data validation in Google Sheets

[Polish version](README_PL.md)

## 1. Purpose

The [`opus_validation_report_script.gs`](opus_validation_report_script.gs) script supports periodic data quality and consistency checks for the OPUS – Wars of the Quill project. It validates selected letter manifestation fields, authority records and cross-sheet relationships. Results are written to a separate `Validation report` sheet.

The script does not automatically correct source data, modify source sheet formatting, or add comments or technical columns to source sheets. It does not replace scholarly verification of historical data.

## 2. Requirements and installation

The tool is designed for Google Sheets (Google Apps Script, V8 runtime), not Microsoft Excel. XLSX files must first be opened or converted to Google Sheets format.

1. Open the project spreadsheet in Google Sheets.
2. Select **Extensions → Apps Script**.
3. Paste the contents of `opus_validation_report_script.gs` into `Code.gs`, replacing the previous validation script.
4. Save the project and reload the spreadsheet.
5. Select **OPUS - Validation → Run full validation**. Authorization may be required on the first run.
6. Review the results in the `Validation report` sheet.

No additional libraries or web app deployment are required.

## 3. Data structure

The script expects the following sheet names:

| Sheet | Primary identifier or relationship key |
| --- | --- |
| `Letter manifestations` | `letter_manifestation_ID` |
| `People` | `person_ID` |
| `Places` | `place_ID` |
| `Political entities` | `political_entity_ID` |
| `Institutions` | `institution_ID` |
| `People Forms` | `letter_manifestation_ID`, `person_ID` |
| `Places Forms` | `letter_manifestation_ID`, `place_ID` |
| `Political entities Forms` | `letter_manifestation_ID`, `political_entity_ID` |
| `Letter aggregations` | `letter_aggregation_id`, `letter_manifestation_ID` |

The first row of each sheet contains headers, and data starts in row 2. In particular, cell A1 of `Letter manifestations` should contain `letter_manifestation_ID` in the current model layout.

Columns are resolved by header name rather than fixed column numbers. Header matching ignores case and leading or trailing whitespace. Reordering columns or adding fields generally does not require changes to the script. New fields, however, are not automatically validated.

A missing required sheet or header, or an ambiguous required header, is reported as `STRUCTURE:` and dependent checks are skipped. Other available checks continue. The script does not globally validate every header, only those required by its validation rules.

Supported multivalued fields use `|` as the separator, e.g. `person_1 | person_2`. Whitespace around individual items is ignored. Identifier and controlled vocabulary comparisons are case-sensitive.

Empty rows, including rows containing only formulas that return empty strings, are skipped. In `Letter manifestations`, a row containing data exclusively in excluded fields is also not treated as a record to validate.

## 4. Letter manifestations validation

| Field or field group | Validation rule |
| --- | --- |
| `letter_manifestation_ID` | Presence of an ID in a non-empty record and ID uniqueness. |
| `document_type` | Controlled vocabulary: `manuscript`, `print`, `digital`. |
| `date_of_letter` | Date format and calendar validity, including incomplete dates. |
| `date_of_letter_certainty`, `author_certainty`, `recipient_certainty`, `origin_place_certainty`, `destination_place_certainty` | Controlled vocabulary: `inferred`, `approximate`, `uncertain`, `certain`. |
| `author_ID`, `recipient_ID` | Each ID must exist in at least one of the `People`, `Political entities`, or `Institutions` authority tables. Multivalued lists are supported. |
| `origin_place_ID`, `destination_place_ID` | Each single ID must exist in `Places`. |
| `people_mentioned_IDs` | Each ID must exist in `People`. |
| `political_entities_mentioned_IDs` | Each ID must exist in `Political entities`. |
| `places_mentioned_IDs` | Each ID must exist in `Places`. |
| Corresponding names and IDs across seven relationship groups | Comparison of non-empty item counts for authors, recipients, origin and destination places, mentioned people, political entities and places. A mismatch produces a warning. |
| `languages` | Every list item must belong to `English`, `Latin`, `Italian`. For example, `English | Italian` is valid. |

Empty items in ID and language lists (e.g. `person_1||person_2`) are reported as errors. Name/ID matching checks item counts, not semantic agreement with authority records or item order. If any of the three potential author/recipient authority tables is unavailable or has an invalid ID header, author and recipient ID existence checks are skipped to avoid false errors.

### Letter dates

- `1677-02-28` – valid complete date.
- `1677-02-00` – unknown day.
- `1677-00-00` – unknown month and day.
- `1677-00-15`, `1677-02-31`, `0000-00-00` – invalid.
- `1615–1645` – a date range, not supported in `date_of_letter`.

Valid native Google Sheets date values are also accepted. This field is not restricted to the year ranges 1300–1800 or 1–2000; textual dates require a four-digit year greater than zero. Empty dates, languages and controlled vocabulary fields do not independently generate errors.

### Fields excluded from validation

The following 16 fields (AG–AV in the current layout) are not validated in `Letter manifestations`:

| Field | Field |
| --- | --- |
| `keywords_manual` | `keywords_aggregated` |
| `repository_name` | `repository_ID` |
| `shelfmark` | `shelfmark_for_original` |
| `print_information` | `letter_url` |
| `transcription` | `scan` |
| `notes` | `date_of_letter_OLD` |
| `is_completed` | `project_person` |
| `is_checked` | `Ready for EMLO` |

Consequently, repository references, letter URLs, transcription and scan URLs, and workflow status fields are not checked. This exclusion applies to the main sheet only; Wikidata and `Institutions` authority table validation remain active. Other descriptive fields not listed in the validation table (e.g. `incipit`, `abstract`, `*_as_marked` fields) have no dedicated validation rules.

## 5. Authority table validation

For all four authority tables, the script checks identifier presence and uniqueness, name presence, and suspicious leading zeros in identifiers (e.g. `place_01`). If `wikidata_url` is provided, its format must be `https://www.wikidata.org/wiki/Q` followed by at least one digit. The script does not check URL availability or whether it identifies the correct Wikidata entity.

| Authority table | Additional checks |
| --- | --- |
| `People` | Life dates (`birthdate`, `deathdate`), chronological order of years, `birthplace_id` and `deathplace_id` in `Places`. |
| `Places` | Numeric coordinates: `latitude` from −90 to 90, `longitude` from −180 to 180. |
| `Political entities` | `start_date`, `end_date`, chronological order of years, `founder_id`, `successor_id`, `old_person_ID` references to `People`. |
| `Institutions` | `location_ID` reference to `Places`. |

The plausible year range for authority tables is 1–2000 inclusive. Native dates and identifiable four-digit years in textual values are checked. Historical textual date expressions containing digits and a permitted set of characters are also accepted. If a single year cannot be extracted (e.g. a date range), chronological comparison may be skipped. This is not a full calendar validation of authority dates.

## 6. Relationship table validation

In `People Forms`, `Places Forms` and `Political entities Forms`, the script checks whether single letter manifestation identifiers and the corresponding person, place or political entity identifiers exist in their target sheets. Missing IDs in non-empty rows produce warnings. Name forms and pair uniqueness are not checked in these three tables.

In `Letter aggregations`, the script checks the presence of `letter_aggregation_id` and `letter_manifestation_ID`, whether the manifestation exists in `Letter manifestations`, and the uniqueness of the identifier pair. The same aggregation ID may occur in multiple rows provided the pairs are not duplicated. Aggregation IDs are not checked against a separate authority table.

## 7. Validation report

Each run creates or overwrites `Validation report`, moves it to the last position in the spreadsheet, freezes the first row and adjusts column widths. The sheet is automatically expanded if necessary. The report contains six columns:

| Header | Meaning |
| --- | --- |
| `Sheet` | Source sheet name. |
| `Row` | Row number in the source sheet (header = 1). |
| `Column number` | One-based column number; may be empty for a missing header or sheet. |
| `Column name` | Source header or expected name of a missing field. |
| `Problem description` | Description of the issue in English. |
| `Validation date` | Timestamp of the validation run. |

The issue type is encoded in the description, not in a separate column:

- `STRUCTURE:` – schema issue; some checks may not have been performed.
- `WARNING:` – warning (e.g. name/ID count mismatch, missing ID in a Forms table).
- Description without a prefix – data error.

The number of issues is not the number of invalid records: one row may generate multiple report entries. When no issues are found, only the header row remains. The report is not an audit history; previous report contents and formatting are cleared. To retain an audit history, save a copy of the report before running validation again.

## 8. Configuration and maintenance

- `SHEETS` – source and report sheet names.
- `LM_EXCLUDED` – fields ignored when determining whether a letter manifestation row contains data. Actual validation rules are explicitly defined in `validateLetters`; adding a field to `LM_EXCLUDED` does not by itself disable an existing validation rule for that field.
- `ALLOWED_LANGUAGES`, `ALLOWED_CERTAINTY`, `ALLOWED_DOCUMENT_TYPES` – controlled vocabularies defined in code; the script does not automatically read Google Sheets cell validation rules.
- `PLAUSIBLE_YEAR_MIN`, `PLAUSIBLE_YEAR_MAX` – authority table year range.

Update the code when sheet names, validated header names, controlled vocabularies or model rules change. Adding a column alone does not automatically introduce a new check.

An issue-free report only means that the rules executed did not detect any problems. It does not establish full data completeness or historical accuracy, verify letter contents against transcriptions, or replace quality checks for LPG or EMLO exports.
