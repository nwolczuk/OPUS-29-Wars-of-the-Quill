# Google Sheets validation formulas – OPUS

[Polish documentation](README_PL.md) | [English documentation](README_EN.md) | [Validation script](opus_validation_report_script.gs)

## 1. Purpose of this document

This document contains optional Google Sheets formulas supporting ongoing data quality checks in the OPUS – Wars of the Quill project. It complements the current `opus_validation_report_script.gs` script rather than replacing it.

The formulas help detect missing identifiers, duplicates, invalid references, discrepancies between the numbers of names and IDs, and values outside the controlled vocabularies. A full audit of all sheets and generation of the `Validation report` sheet remain the responsibility of the Google Apps Script.

## 2. Technical assumptions and scope

- The formulas are intended for Google Sheets, not Microsoft Excel.
- The first row contains headers, and data starts in row 2.
- The header in A1 of the `Letter manifestations` sheet is `letter_manifestation_ID`.
- The examples correspond to the current column layout. The script resolves headers dynamically, but the formulas use cell addresses; their references must be checked after structural changes.
- The argument separator is a semicolon (`;`); other locale settings may require a comma. Function names are given in English.
- Multi-valued lists are separated by `|`, e.g. `person_1 | person_2`. Spaces around items are ignored; empty items in ID and language lists are errors.
- Empty optional values are accepted. Required IDs and authority names are checked in non-empty records.

### 2.1. Sheets covered by validation

| Sheet | Primary key fields |
| --- | --- |
| `Letter manifestations` | A – `letter_manifestation_ID` |
| `People` | A – `person_ID` |
| `Places` | A – `place_ID` |
| `Political entities` | A – `political_entity_ID` |
| `Institutions` | A – `institution_ID` |
| `People Forms` | A – `letter_manifestation_ID`, B – `person_ID` |
| `Places Forms` | A – `letter_manifestation_ID`, B – `place_ID` |
| `Political entities Forms` | A – `letter_manifestation_ID`, B – `political_entity_ID` |
| `Letter aggregations` | A – `letter_aggregation_id`, B – `letter_manifestation_ID` |

### 2.2. Map of validated fields in Letter manifestations

| Column | Header | Validation |
| --- | --- | --- |
| A | `letter_manifestation_ID` | Presence, uniqueness |
| D | `document_type` | Document type vocabulary |
| E | `date_of_letter` | Complete or incomplete date |
| F | `date_of_letter_certainty` | Certainty vocabulary |
| H / I | `author_name` / `author_ID` | Name/ID counts; references to agent authority tables |
| K | `author_certainty` | Certainty vocabulary |
| L / M | `recipient_name` / `recipient_ID` | Name/ID counts; references to agent authority tables |
| O | `recipient_certainty` | Certainty vocabulary |
| P / Q | `origin_place_name` / `origin_place_ID` | Name/ID counts; reference to `Places` |
| S | `origin_place_certainty` | Certainty vocabulary |
| T / U | `destination_place_name` / `destination_place_ID` | Name/ID counts; reference to `Places` |
| W | `destination_place_certainty` | Certainty vocabulary |
| X | `languages` | Language vocabulary; multi-valued list |
| AA / AB | `people_mentioned_names` / `people_mentioned_IDs` | Name/ID counts; references to `People` |
| AC / AD | `political_entities_mentioned_names` / `political_entities_mentioned_IDs` | Name/ID counts; references to `Political entities` |
| AE / AF | `places_mentioned_names` / `places_mentioned_IDs` | Name/ID counts; references to `Places` |

In the current layout of the `Letter manifestations` sheet, both B and D have the header `document_type`. The script accepts this specific case without issuing a duplicate-header warning. Document type validation (both in the script and in the formula) applies exclusively to column D. Values in column B are not validated. These two columns should not be reordered while they retain identical headers.

### 2.3. Excluded fields

No validation formulas are applied to the following 16 fields (AG–AV) in `Letter manifestations`:

| Column | Field | Column | Field |
| --- | --- | --- | --- |
| AG | `keywords_manual` | AH | `keywords_aggregated` |
| AI | `repository_name` | AJ | `repository_ID` |
| AK | `shelfmark` | AL | `shelfmark_for_original` |
| AM | `print_information` | AN | `letter_url` |
| AO | `transcription` | AP | `scan` |
| AQ | `notes` | AR | `date_of_letter_OLD` |
| AS | `is_completed` | AT | `project_person` |
| AU | `is_checked` | AV | `Ready for EMLO` |

The exclusion applies to the first sheet, not to the authority tables. Validation of `wikidata_url` and `Institutions` remains within the scope of the tool. Other descriptive fields, such as `incipit`, `abstract` and `*_as_marked`, do not have separate rules in the script.

### 2.4. Applying the formulas

The examples are written in the context of the source sheet specified in each section. However, placing the formulas in a separate validation sheet (e.g. `LM checks`) is recommended so that they do not affect the script's detection of non-empty records.

To do this, prefix each local reference with the source sheet name. For example: `A2` → `'Letter manifestations'!A2`, `B2:AF2` → `'Letter manifestations'!B2:AF2`, `$A$2:A2` → `'Letter manifestations'!$A$2:A2`. References that already point to other sheets remain unchanged. The overall status formulas, by contrast, refer to cells containing validation results in the validation sheet.

Copy the formulas down from row 2, keeping the row numbers aligned with the data. Authority table ranges in the examples are open-ended (from row 2 to the end of the column), so they include new records. For large datasets, they can be restricted to the actual data range, e.g. `$A$2:$A$1000`, provided the sheet has at least 1,000 rows. Restricted ranges reduce computational cost but must be updated when records are added.

## 3. Identifier validation

### 3.1. Missing ID in a non-empty record

`Letter manifestations`: check data in B–AF, excluding fields AG–AV.

```excel
=IF(AND(TRIM(A2)="";SUMPRODUCT(--(LEN(TRIM(B2:AF2))>0))>0);"ERROR: missing ID";"OK")
```

In a separate validation sheet, the same formula can be pasted directly in the following form:

```excel
=IF(AND(TRIM('Letter manifestations'!A2)="";SUMPRODUCT(--(LEN(TRIM('Letter manifestations'!B2:AF2))>0))>0);"ERROR: missing ID";"OK")
```

For authority tables, replace B–AF with the range of all remaining data fields: B–L for `People` and `Political entities`, and B–F for `Places` and `Institutions`. A completely empty row, including a row with formulas returning empty strings, is not an error. A row containing data only in AG–AV is also skipped in the first sheet.

### 3.2. Duplicate IDs

Applies to `Letter manifestations` and the four authority tables. The formula below is case-sensitive and, like the script, flags the second and subsequent occurrences of an ID rather than the first.

```excel
=IF(TRIM(A2)="";"OK";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(A2);TRIM($A$2:A2))))>1;"ERROR: duplicate ID";"OK"))
```

Do not apply this rule to a single ID column in the Forms tables or `Letter aggregations`: repeated IDs are permitted in relationships.

### 3.3. Leading zeros in authority IDs

Applies only to `People`, `Places`, `Political entities` and `Institutions`.

```excel
=IF(REGEXMATCH(TRIM(TO_TEXT(A2));"^[A-Za-z]+_0+[0-9]+$");"ERROR: suspicious leading zero in ID";"OK")
```

For example, `place_01` is flagged, while `place_1` is not. This rule does not provide a complete syntax check for all identifiers.

### 3.4. Missing authority name

In all four authority tables, the name is in column B. The formula below detects a missing name in a non-empty row (example for `People`).

```excel
=IF(AND(TRIM(B2)="";SUMPRODUCT(--(LEN(TRIM(A2:L2))>0))>0);"ERROR: missing authority name";"OK")
```

Use A–L for `Political entities` as well, and A–F for `Places` and `Institutions`.

## 4. Cross-sheet reference validation

### 4.1. Authors and recipients – agent authority tables

An author or recipient may be a person, a political entity or an institution. Each item in the ID list must occur in at least one of the `People`, `Political entities` or `Institutions` authority tables. Formula for `author_ID` (I2):

```excel
=LET(raw;TRIM(I2);IF(raw="";"OK";IF(REGEXMATCH(raw;"(^|\|)\s*(\||$)");"ERROR: empty ID list item";LET(ids;SPLIT(raw;"|";FALSE;FALSE);catalog;VSTACK(People!$A$2:$A;'Political entities'!$A$2:$A;Institutions!$A$2:$A);hits;MAP(ids;LAMBDA(item;SUM(ARRAYFORMULA(--EXACT(TRIM(item);TRIM(catalog))))));IF(MIN(hits)=0;"ERROR: unknown agent ID";"OK")))))
```

For `recipient_ID`, replace I2 with M2. The formula supports, for example, `person_1 | entity_19`, provided that both IDs exist in the authority tables. It does not require all IDs to belong to the same authority table.

The script skips the agent ID existence check if any of the three authority tables or its required header is missing. The formula assumes that all authority tables exist and have IDs in A; it does not reproduce the automatic detection of structural problems.

### 4.2. Places of origin and destination

`origin_place_ID` (Q2):

```excel
=IF(TRIM(Q2)="";"OK";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(Q2);TRIM(Places!$A$2:$A))))=0;"ERROR: place reference not found";"OK"))
```

For `destination_place_ID`, use U2. These are single-reference fields, not ID lists. Their values must not be separated by `|`.

### 4.3. References in authority tables

Use the pattern from Section 4.2, changing the cell address and target sheet according to the table below.

| Source sheet | Field | Cell | Target authority table (ID in A) |
| --- | --- | --- | --- |
| `People` | `birthplace_id` | F2 | `Places` |
| `People` | `deathplace_id` | H2 | `Places` |
| `Political entities` | `founder_id` | F2 | `People` |
| `Political entities` | `successor_id` | H2 | `People` |
| `Political entities` | `old_person_ID` | L2 | `People` |
| `Institutions` | `location_ID` | E2 | `Places` |

Example for `old_person_ID`:

```excel
=IF(TRIM(L2)="";"OK";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(L2);TRIM(People!$A$2:$A))))=0;"ERROR: person reference not found";"OK"))
```

In the current layout, `old_person_ID` is in L, not K. The field in K (`political identity`) is not this identifier.

## 5. Multi-valued list validation

### 5.1. IDs of mentioned people, political entities and places

Example for `people_mentioned_IDs` (AB2):

```excel
=LET(raw;TRIM(AB2);IF(raw="";"OK";IF(REGEXMATCH(raw;"(^|\|)\s*(\||$)");"ERROR: empty ID list item";LET(ids;SPLIT(raw;"|";FALSE;FALSE);hits;MAP(ids;LAMBDA(item;SUM(ARRAYFORMULA(--EXACT(TRIM(item);TRIM(People!$A$2:$A))))));IF(MIN(hits)=0;"ERROR: unknown person ID";"OK")))))
```

For the remaining fields, apply the following substitutions:

| Field | Cell | Target authority table | Message |
| --- | --- | --- | --- |
| `people_mentioned_IDs` | AB2 | `People` | `ERROR: unknown person ID` |
| `political_entities_mentioned_IDs` | AD2 | `Political entities` | `ERROR: unknown political entity ID` |
| `places_mentioned_IDs` | AF2 | `Places` | `ERROR: unknown place ID` |

Enclose sheet names containing spaces in single quotation marks, e.g. `'Political entities'!$A$2:$A`.

### 5.2. Matching name and ID counts

Example for `people_mentioned_names` (AA2) and `people_mentioned_IDs` (AB2). The formula counts only non-empty list items, even when the lists contain whitespace-only items or redundant separators. Two empty lists are considered consistent.

```excel
=LET(names;TRIM(AA2);ids;TRIM(AB2);n;IF(names="";0;SUM(ARRAYFORMULA(--(LEN(TRIM(SPLIT(names;"|";FALSE;FALSE)))>0))));m;IF(ids="";0;SUM(ARRAYFORMULA(--(LEN(TRIM(SPLIT(ids;"|";FALSE;FALSE)))>0))));IF(n=m;"OK";"WARNING: name/ID count mismatch"))
```

Apply the same approach to all seven pairs:

| Relationship | Names | IDs |
| --- | --- | --- |
| Authors | H2 | I2 |
| Recipients | L2 | M2 |
| Places of origin | P2 | Q2 |
| Places of destination | T2 | U2 |
| Mentioned people | AA2 | AB2 |
| Mentioned political entities | AC2 | AD2 |
| Mentioned places | AE2 | AF2 |

A count mismatch is a warning, including for relationships with a single ID. Neither the formula nor the script verifies that a name corresponds to the correct authority record or that the order of items matches. Empty items in ID lists are detected by the separate rules in Sections 4.1 and 5.1.

## 6. Date validation

### 6.1. Date of the letter (`date_of_letter`, E2)

Text dates use the `YYYY-MM-DD` format. `00` is permitted for an unknown day, and `00-00` for an unknown month and day. The script checks calendar validity, including leap years. The formula below reproduces this logic for text dates while also accommodating dates recognised by Google Sheets.

```excel
=LET(raw;TRIM(TO_TEXT(E2));IF(raw="";"OK";IF(ISNUMBER(E2);IF(ISDATE(E2);IF(YEAR(E2)>=1;"OK";"ERROR: invalid date");"CHECK: numeric value; verify date type");IF(NOT(REGEXMATCH(raw;"^[0-9]{4}-[0-9]{2}-[0-9]{2}$"));"ERROR: invalid date format";LET(yr;VALUE(LEFT(raw;4));mo;VALUE(MID(raw;6;2));dy;VALUE(RIGHT(raw;2));leap;OR(MOD(yr;400)=0;AND(MOD(yr;4)=0;MOD(yr;100)<>0));maxday;SWITCH(mo;1;31;2;IF(leap;29;28);3;31;4;30;5;31;6;30;7;31;8;31;9;30;10;31;11;30;12;31;0);IF(AND(yr>=1;mo<=12;IF(mo=0;dy=0;dy<=maxday));"OK";"ERROR: invalid calendar date"))))))
```

| Text value | Result |
| --- | --- |
| `1677-02-28` | OK |
| `1677-02-00` | OK |
| `1677-00-00` | OK |
| `1600-02-29` | OK |
| `1700-02-29` | ERROR |
| `1677-00-15` | ERROR |
| `1677-02-31` | ERROR |
| `0000-00-00` | ERROR |
| `1615–1645` | ERROR |
| Empty cell | OK |

Incomplete and historical dates are best stored as text to avoid automatic conversion. Native date values are accepted by the script. The formula cannot guarantee identical recognition of the JavaScript `Date` type, so it returns `CHECK:` for an unrecognised numeric value instead of determining its validity. Neither the 1–2000 nor the 1300–1800 year range applies to `date_of_letter`; text dates require a positive four-digit year.

### 6.2. Year ranges in authority tables

The plausible year range in the script is 1–2000 inclusive. This applies to `birthdate` and `deathdate` in `People` and `start_date` and `end_date` in `Political entities` (columns D and E in both authority tables).

The following supplementary formula checks simple expressions with a single four-digit year, as well as native dates. More complex expressions are referred for manual review or full script validation. This is not a comprehensive date format rule for authority tables.

```excel
=LET(raw;TRIM(TO_TEXT(D2));IF(raw="";"OK";IF(AND(ISNUMBER(D2);ISDATE(D2));IF(AND(YEAR(D2)>=1;YEAR(D2)<=2000);"OK";"ERROR: year outside 1–2000");IF(REGEXMATCH(raw;"^[0-9]{4}(-[0-9]{2}-[0-9]{2})?$");IF(AND(VALUE(LEFT(raw;4))>=1;VALUE(LEFT(raw;4))<=2000);"OK";"ERROR: year outside 1–2000");"CHECK: historical date text; use script"))))
```

For the end date, use E2. The script also accepts other historical expressions containing digits and permitted characters, checks recognised four-digit years in date ranges, and does not require a complete calendar date. A `CHECK:` message therefore does not indicate a script error.

### 6.3. Chronological order of life dates and political entity dates

The formula below compares the years of two simple date expressions or native dates. If the years cannot be determined in this way, it returns `CHECK:`. It applies to `People` and `Political entities` (D2 and E2).

```excel
=LET(a;TRIM(TO_TEXT(D2));b;TRIM(TO_TEXT(E2));IF(OR(a="";b="");"OK";LET(startyr;IF(AND(ISNUMBER(D2);ISDATE(D2));YEAR(D2);IF(REGEXMATCH(a;"^[0-9]{4}(-[0-9]{2}-[0-9]{2})?$");VALUE(LEFT(a;4));0));endyr;IF(AND(ISNUMBER(E2);ISDATE(E2));YEAR(E2);IF(REGEXMATCH(b;"^[0-9]{4}(-[0-9]{2}-[0-9]{2})?$");VALUE(LEFT(b;4));0));IF(OR(startyr<1;startyr>2000;endyr<1;endyr>2000);"CHECK: year unavailable or outside range";IF(startyr>endyr;"ERROR: end/death year earlier than start/birth year";"OK")))))
```

The script also compares years in other expressions if exactly one year can be extracted from each field. For multi-year ranges, it may skip the chronological comparison. The formula does not compare days or months.

## 7. Wikidata URL validation

Applies to the `People`, `Places` and `Political entities` authority tables (C2) and `Institutions` (D2). Example for C2:

```excel
=IF(TRIM(C2)="";"OK";IF(REGEXMATCH(TRIM(C2);"^https://www\.wikidata\.org/wiki/Q[0-9]+$");"OK";"ERROR: invalid Wikidata URL"))
```

Valid format: `https://www.wikidata.org/wiki/Q12345`. The rule checks the URL format, not page availability or entity identity. It does not apply to `letter_url`, `transcription` or `scan`.

## 8. Document type and certainty vocabulary validation

### 8.1. Document type (D2)

```excel
=IF(TRIM(D2)="";"OK";IF(REGEXMATCH(TRIM(D2);"^(manuscript|print|digital)$");"OK";"ERROR: unsupported document type"))
```

### 8.2. Degree of certainty (F2)

```excel
=IF(TRIM(F2)="";"OK";IF(REGEXMATCH(TRIM(F2);"^(inferred|approximate|uncertain|certain)$");"OK";"ERROR: unsupported certainty"))
```

Apply the same formula to F, K, O, S and W. The vocabularies correspond to the `ALLOWED_DOCUMENT_TYPES` and `ALLOWED_CERTAINTY` constants in the script. Empty fields are accepted, values are case-sensitive, and multiple values are not permitted here.

## 9. Language validation (X2)

Allowed values: `English`, `Latin`, `Italian`. The field may contain more than one language separated by `|`.

```excel
=IF(TRIM(X2)="";"OK";IF(REGEXMATCH(TRIM(X2);"^(English|Latin|Italian)(\s*\|\s*(English|Latin|Italian))*$");"OK";"ERROR: unsupported language or empty list item"))
```

| Value | Result |
| --- | --- |
| `English` | OK |
| `English \| Italian` | OK |
| `Latin\|English\|Italian` | OK |
| `English\|\|Italian` | ERROR |
| `English\|` | ERROR |
| `French` | ERROR |
| `english` | ERROR |
| Empty cell | OK |

The vocabulary corresponds to `ALLOWED_LANGUAGES` in the code. Repeating a valid language is not a separate error in the current script.

## 10. Geographic coordinate validation

Applies to `Places`. Empty values are accepted. The formulas check numeric conversion and range, rejecting Boolean values.

### 10.1. Latitude (D2), −90 to 90

```excel
=IF(TRIM(TO_TEXT(D2))="";"OK";IF(ISLOGICAL(D2);"ERROR: latitude is not numeric";IFERROR(IF(ABS(VALUE(D2))<=90;"OK";"ERROR: latitude out of range");"ERROR: latitude is not numeric")))
```

### 10.2. Longitude (E2), −180 to 180

```excel
=IF(TRIM(TO_TEXT(E2))="";"OK";IF(ISLOGICAL(E2);"ERROR: longitude is not numeric";IFERROR(IF(ABS(VALUE(E2))<=180;"OK";"ERROR: longitude out of range");"ERROR: longitude is not numeric")))
```

Conversion of numeric text using `VALUE` depends on locale settings and may differ from JavaScript's `Number()`. Coordinates are best stored as numbers rather than text. The rules do not verify the geographic accuracy of the location.

## 11. Relationship table validation

### 11.1. Forms tables

Applies to `People Forms`, `Places Forms` and `Political entities Forms`. Each non-empty row should have both IDs. A missing ID is a warning, and a reference that does not exist is an error. Example formula for `People Forms`, A2 (letter manifestation):

```excel
=IF(SUMPRODUCT(--(LEN(TRIM(A2:D2))>0))=0;"OK";IF(TRIM(A2)="";"WARNING: missing letter_manifestation_ID";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(A2);TRIM('Letter manifestations'!$A$2:$A))))=0;"ERROR: letter manifestation not found";"OK")))
```

For B2 (`person_ID`):

```excel
=IF(SUMPRODUCT(--(LEN(TRIM(A2:D2))>0))=0;"OK";IF(TRIM(B2)="";"WARNING: missing person_ID";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(B2);TRIM(People!$A$2:$A))))=0;"ERROR: person reference not found";"OK")))
```

In `Places Forms`, replace `person_ID` with `place_ID` and `People` with `Places`. In `Political entities Forms`, use `political_entity_ID` and `'Political entities'`. The A–D range corresponds to the current layout of these three sheets. The script does not check the validity of name variants or the uniqueness of ID pairs in the Forms tables.

### 11.2. Letter aggregations

A2 contains `letter_aggregation_id`, and B2 contains `letter_manifestation_ID`. Both are required in a non-empty row. Completeness check:

```excel
=IF(AND(TRIM(A2)="";TRIM(B2)="");"OK";IF(OR(TRIM(A2)="";TRIM(B2)="");"ERROR: incomplete aggregation relation";"OK"))
```

Reference check for B2:

```excel
=IF(TRIM(B2)="";"OK";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(B2);TRIM('Letter manifestations'!$A$2:$A))))=0;"ERROR: letter manifestation not found";"OK"))
```

Check for repeated occurrences of the same pair (second and subsequent occurrences):

```excel
=IF(OR(TRIM(A2)="";TRIM(B2)="");"OK";IF(SUM(ARRAYFORMULA(--EXACT(TRIM(A2);TRIM($A$2:A2))*--EXACT(TRIM(B2);TRIM($B$2:B2))))>1;"ERROR: duplicate aggregation/manifestation pair";"OK"))
```

A single aggregation may include multiple manifestations. The existence of the aggregation ID in a separate authority table is not checked. If additional columns are introduced in the future, the condition for detecting non-empty rows must be adjusted.

## 12. Overall record status

A separate validation sheet can combine the results of several formulas, e.g. in columns B–K, with the overall status in L. Adjust the range to the actual number of checks.

```excel
=IF(COUNTIF(B2:K2;"ERROR:*")>0;"REQUIRES CORRECTION";IF(COUNTIF(B2:K2;"WARNING:*")+COUNTIF(B2:K2;"CHECK:*")>0;"REVIEW";IF(COUNTIF(B2:K2;"OK")=COLUMNS(B2:K2);"OK";"NOT CHECKED / INCOMPLETE")))
```

An `OK` status does not establish that the data is complete or historically accurate. It means only that the applied formulas have not flagged any problems. `CHECK:` is an additional supplementary formula status, not a prefix used by the script.

## 13. Conditional formatting

Optionally, results in the validation sheet can be highlighted using conditional formatting. For the B2:K range, apply the following custom rules:

```excel
=LEFT(B2;6)="ERROR:"
```

```excel
=OR(LEFT(B2;8)="WARNING:";LEFT(B2;6)="CHECK:")
```

The first rule can highlight errors; the second can highlight warnings and cases requiring review. These rules are not installed automatically by the script. The script does not change the formatting of source sheets.

## 14. Organisation of validation sheets

Example headers for a separate `LM checks` sheet:

| Validation column | Function |
| --- | --- |
| `VALID_ID` | ID presence |
| `VALID_UNIQUE_ID` | ID uniqueness |
| `VALID_REF_*` | References to authority tables (a separate column for each relationship) |
| `VALID_PAIR_*` | Matching name and ID counts |
| `VALID_DATE` | Date of the letter |
| `VALID_DOCUMENT_TYPE` | Document type |
| `VALID_CERTAINTY_*` | Individual certainty fields |
| `VALID_LANGUAGES` | Languages |
| `VALID_STATUS` | Overall result |

These names are organisational suggestions, not part of the OPUS data model. Do not add these columns to the source data range unnecessarily: a non-empty result from a technical formula may cause the script to treat an empty row as a record. The script does not use the results of these formulas and calculates the report independently.

## 15. Full report and limitations

Running **OPUS - Validation → Run full validation** creates or overwrites the `Validation report` sheet. The report contains the columns `Sheet`, `Row`, `Column number`, `Column name`, `Problem description`, `Validation date`.

- `STRUCTURE:` – a problem with the required structure (a missing sheet/header or an ambiguous header); dependent validation may be skipped.
- `WARNING:` – a warning, e.g. a name/ID count mismatch.
- Description without a prefix – a data error.

The script resolves columns by their headers, skips empty rows, accepts the duplicate `document_type` header case described in Section 2.2 without issuing a warning, and reports other problems with the required structure. The formulas are supplementary, use fixed cell addresses and do not reproduce all these mechanisms. They may also interpret number/date formats and unusual whitespace differently (`TRIM` in Google Sheets may also reduce internal spaces). `EXACT` is used for case-sensitive comparisons, in line with the code. The functions `LET`, `MAP`, `LAMBDA`, `VSTACK` and `SPLIT` use Google Sheets syntax.

After changes to the vocabularies or model structure, update the formulas accordingly and, if the validation requirements have changed, update the script. Configuration details (`SHEETS`, `LM_EXCLUDED`, `ALLOWED_*`, `PLAUSIBLE_YEAR_MIN`, `PLAUSIBLE_YEAR_MAX`) are described in [README_EN.md](README_EN.md).

The examples were developed using the current `opus_validation_report_script.gs` file and the data model headers. They have not been executed in Google Sheets; testing on a copy of the workbook is recommended before applying them on a large scale, particularly with regard to locale settings and date types. The full script report remains the primary data audit mechanism.
