# OPUS LPG Converter 1.2

A converter for transforming OPUS metadata from XLSX into a static Labeled Property Graph (LPG). The resulting graph requires neither a server nor a graph database. The script does not modify the workbook, query external services, or perform network analysis.

## Installation

Python 3.10 or later and the `openpyxl` library are required.

```sh
python -m venv .venv
```

Activate the virtual environment on Windows (PowerShell):

```powershell
.venv\Scripts\Activate.ps1
```

On Linux and macOS:

```sh
source .venv/bin/activate
```

Install the dependencies:

```sh
python -m pip install -r requirements.txt
```

## Usage

From the directory containing `converter.py` and `mapping.json`:

```sh
python converter.py OPUS_data_model.xlsx
```

If the workbook is located outside the converter directory, specify its path. The default output directory is `output/` in the current working directory. Paths containing spaces must be enclosed in quotation marks.

Additional output formats and the provenance index:

```sh
python converter.py OPUS_data_model.xlsx --output output --formats pg-json graphml csv --provenance
```

| Argument | Description |
|---|---|
| `source` | Path to the XLSX file. |
| `--output` | Output directory. |
| `--mapping` | Alternative mapping file; defaults to `mapping.json` in the script directory. |
| `--formats` | Optional `graphml` and `csv` formats; PG-JSON is always generated. |
| `--provenance` | Write an additional provenance index for graph elements. |

When the converter is run again, files with the same names are overwritten. Optional files from previous runs are not deleted automatically; a separate output directory is recommended for each data version. If a run fails, do not use the output files until a successful conversion has been completed. An existing report may belong to a previous run.

## Configuration exclusions

The scope of conversion is defined in `mapping.json`. By default, all columns in mapped worksheets are included unless explicitly excluded. The XLSX file remains unchanged.

### Worksheets

The `excluded_worksheets` field is located at the top level of the configuration, alongside `version` and `sheets`. Example:

```json
"excluded_worksheets": ["Working notes", "Drafts"]
```

The list is empty by default. Both additional worksheets that are not covered by the mapping and worksheets that are already mapped can be specified. An excluded worksheet is not processed, does not have to be present in the workbook, and produces no nodes or edges. The absence of a specified worksheet is reported. An unmapped worksheet that has not been explicitly excluded is skipped with an `unmapped_sheet` warning; including it requires an explicit mapping.

If all target worksheets for a relationship rule are excluded, the rule is disabled. If only some are excluded, references are resolved solely against the remaining target worksheets. References that cannot be resolved within this restricted scope are reported. Identifiers stored in source cells that remain included are retained as properties. No placeholder nodes are created. The report lists disabled and restricted rules in the `exclusions` section.

### Columns

The `excluded_columns` field belongs to the configuration of an individual worksheet within the `sheets` object. In the supplied mapping, the `sheets` → `Letter manifestations` section contains:

```json
"excluded_columns": [
  "transcription",
  "scan",
  "notes",
  "date_of_letter_OLD",
  "is_completed",
  "project_person",
  "is_checked",
  "for Barcelona"
]
```

The snippets above show individual fields of the existing configuration, not complete JSON files. All other mapping rules must be retained. The `excluded_columns` field can be added in the same way to any other mapped worksheet. If the field is omitted, the list is treated as empty.

Worksheet names and original column headers are matched exactly, including case and spaces. If a header occurs more than once, the exclusion applies to all columns with that header. Column names that do not exist are reported as `excluded_column_not_found`; check the report before sharing the graph.

Exclusions are applied before determining whether a row contains data, reading properties, and running value diagnostics. Excluded columns do not generate node or edge properties, are not copied into exports, and do not generate diagnostic entries concerning their contents. A row containing data exclusively in excluded columns does not generate a node. Excluding `notes` from the letter manifestations worksheet does not affect `notes` in other worksheets.

A field required by the active mapping, an identifier field, a reference field, or a field used to generate concepts cannot be excluded without first modifying the corresponding rules and the `required` list. The converter aborts the conversion if such a conflict occurs. Optional edge properties may be excluded independently.

A new output directory is recommended whenever the scope of conversion changes. If the directory contains optional exports from a previous run that are not generated by the current command, the converter refuses to write the output rather than leave outdated files alongside the new graph. It does not delete existing files on its own.

## Output files

| File | Contents |
|---|---|
| `opus_lpg.json` | Canonical LPG in PG-JSON format. |
| `conversion_report.json` | Statistics and diagnostics. |
| `provenance.json` | Optional mapping of graph identifiers to source worksheets, rows, and cells. |
| `opus_lpg.graphml` | Optional directed graph for analytical tools. |
| `nodes.csv`, `edges.csv` | Optional tabular export in UTF-8. |

PG-JSON is the primary format. The document contains `nodes` and `edges` arrays. Each element has `id`, `labels`, and `properties` fields; each edge also has `from` and `to` fields. Property values are arrays of JSON scalars. Edges are directed (the default directionality in PG-JSON), and parallel edges are supported. See [Property Graph Exchange Format, Section 4](https://pg-format.github.io/specification/#pg-json).

The GraphML export uses local XML identifiers (`n0`, `e0`, etc.). The `pg_id` field contains the canonical identifier, `labels` contains the list of labels, and `p:<name>` fields contain properties. The values of all these fields are encoded as JSON in text fields to preserve data types, order, and multiple values. The relevant attributes may need to be transformed before performing numerical calculations or displaying names in Gephi. CSV also preserves labels and properties as JSON. It is not a ready-to-use `neo4j-admin import` format.

## Conversion rules

1. The workbook remains the authoritative source of data. Conversion does not alter spelling, case, Unicode characters, dates, internal spaces, or the meaning of the data. The only text normalization applied is the removal of ordinary spaces (U+0020) from the beginning and end of values and tokens. Tabs, line breaks, and non-breaking spaces remain unchanged.
2. Non-empty row values from included columns are retained as node properties under their original column headers. Exceptions are duplicate headers (e.g. `document_type__B`, `document_type__D`) and columns without headers (e.g. `column__G`). Their mapping is documented in the report. Administrative metadata and references to scans and transcriptions are retained only if the corresponding columns have not been excluded. An empty cell does not generate a property; text consisting entirely of spaces becomes an empty string after normalization. `False` and zero are not treated as missing data.
3. Formulas are not evaluated. Cached formula results are included in the graph where available. Rows containing no non-empty values (including rows with only empty formula results) do not become nodes. Empty or unavailable formula results in active rows are counted in the overall and per-worksheet statistics. Formula expressions are not included in the report. The reading process does not distinguish an empty result from a missing cached result; not all such entries should be treated as errors. Before conversion, save the workbook with up-to-date formula results.
4. Numeric and Boolean values retain their JSON types; text is not interpreted as a number or a date. If Excel returns a native date or time value, it is serialized as an ISO-formatted string, while a duration is serialized as text; these events are reported. PG-JSON has no dedicated date type. Cell formatting, comments, hidden-row status, and the visual presentation of cells are not preserved; the converter is not intended to reconstruct the XLSX workbook.
5. Identifiers are matched exactly after removing leading and trailing spaces, exclusively within the permitted target worksheets. Names are not used for matching. No placeholder nodes are created. Unresolved and ambiguous reference values are retained in the source properties of nodes, without generating edges. The report identifies the source location, token position, permitted target worksheets, and number of matching candidates without copying the reference value.
6. Each entity or form record becomes a separate node, including records with missing or conflicting identifiers. Unique source identifiers are prefixed with the entity type and URL-encoded when generating technical graph identifiers; the source property value is not encoded. In the event of a conflict or missing identifier, `record:<worksheet code>:<row>` is used. Records are not merged. Row-based identifiers may change if a record is moved within the worksheet.
7. Relationship columns specified in `mapping.json` may use `|` as a separator. The full cell value, after removing leading and trailing spaces, is retained as a node property. Each non-empty token generates a separate edge, provided that the reference is unambiguous. Repeated values and their order are preserved. Empty tokens are reported and do not generate edges. Values in columns not covered by the rule are not split.
8. Properties describing a relationship (e.g. `author_certainty`) are copied to the edge only when there is a single reference, without removing them from the node. For multi-valued references, no positional correspondence between names, forms, and certainty values is assumed. These properties remain on the node; the absence of an assignment is reported for resolvable relationships. `MENTIONS` edges are generated exclusively from columns in the letter manifestations worksheet; records from Forms worksheets do not generate additional `MENTIONS` edges.
9. Letter aggregations are represented by an association table: one node is created for each exactly matching `letter_aggregation_id` after the permitted normalization. The `letter_manifestation_ID` property contains values from the corresponding records in their original order, and each resolvable reference generates a separate edge. This is not a general deduplication rule.
10. Keywords from `keywords_manual` and `keywords_aggregated` generate `Concept` nodes shared solely on the basis of exact value matches after removing leading and trailing spaces. Each non-empty token generates a separate `SUBJECT` relationship. Repeated values and differences in case are preserved; empty tokens do not generate concepts. The source of a relationship can be determined from its identifier and the optional provenance index.
11. `founder_id`, `successor_id`, `old_person_ID`, and `political identity` remain properties. No inferences are made about identity, succession, or political affiliation. For non-empty `founder_id` or `successor_id` values, the report indicates that no approved mapping exists. References to scans and transcriptions, if enabled in the configuration, remain properties rather than forming a separate `Document` class.
12. Additional columns in supported worksheets are retained as properties unless excluded. Conversion is aborted if a required, non-excluded worksheet or a column marked as required in the mapping is missing. New, non-excluded worksheets are reported as unmapped; including their contents requires extending the configuration. The converter does not infer their semantics.

## Graph model

`mapping.json` defines node types, identifiers, relationships, multi-valued fields, and edge properties. Nodes:

| Worksheet / source | Labels |
|---|---|
| Letter manifestations | LetterManifestation |
| People | Person |
| Political entities | PoliticalEntity |
| Places | Place |
| Institutions | Institution |
| Letter aggregations | LetterAggregation |
| People Forms | Mention, PersonForm |
| Political entities Forms | Mention, PoliticalEntityForm |
| Places Forms | Mention, PlaceForm |
| Keywords | Concept |

| Edge type | Source | Target |
|---|---|---|
| AUTHOR | LetterManifestation | Person |
| RECIPIENT | LetterManifestation | Person or PoliticalEntity |
| LOCATION_CREATED | LetterManifestation | Place |
| DESTINATION | LetterManifestation | Place |
| MENTIONS | LetterManifestation | Person, Place, or PoliticalEntity |
| SUBJECT | LetterManifestation | Concept |
| HELD_BY | LetterManifestation | Institution |
| BIRTH_PLACE | Person | Place |
| DEATH_PLACE | Person | Place |
| LOCATED_IN | Institution | Place |
| HAS_MANIFESTATION | LetterAggregation | LetterManifestation |
| HAS_MENTION | LetterManifestation | Mention |
| REFERS_TO | Mention | Person, Place, or PoliticalEntity |

Source forms are separate records; the number of such records should not be equated with the number of occurrences in the text. Direct `MENTIONS` edges and paths through `Mention` nodes do not constitute independent observations that can be summed without qualification. Correspondence networks, co-occurrence networks, weights, network metrics, and spatial layouts are outside the scope of the converter.

## Code structure

- `converter.py` – data reading, record model, reference resolution, graph construction, validation, export, and command-line interface.
- `mapping.json` – declarative mapping of the OPUS data model.
- `requirements.txt` – runtime dependencies.
