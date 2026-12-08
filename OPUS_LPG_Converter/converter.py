#!/usr/bin/env python3
"""Convert the OPUS workbook to a static property graph."""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from itertools import zip_longest
from pathlib import Path
from urllib.parse import quote
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils import get_column_letter

VERSION = "1.2.0"
ROOT = Path(__file__).resolve().parent


def compact(value):
    return json.dumps(value, ensure_ascii=False, allow_nan=False, separators=(",", ":"))


def write_json(path, value):
    with path.open("w", encoding="utf-8", newline="\n") as stream:
        json.dump(value, stream, ensure_ascii=False, allow_nan=False, indent=2)
        stream.write("\n")


def scalar(value):
    if isinstance(value, str):
        return value.strip(" ")
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    if type(value) in (bool, int, float):
        if isinstance(value, float) and not math.isfinite(value):
            raise ValueError("Non-finite number in workbook")
        return value
    if value is None:
        return None
    raise ValueError(f"Unsupported cell type: {type(value).__name__}")


def usable_id(value):
    return isinstance(value, str) and value != ""


def encoded(value):
    return quote(value, safe="")


@dataclass
class Record:
    sheet: str
    code: str
    row: int
    values: dict
    cells: dict

    def location(self, field=None):
        result = {"sheet": self.sheet, "row": self.row}
        if field is not None:
            result["field"] = field
            if field in self.cells:
                result["cell"] = self.cells[field]
        return result

    def properties(self):
        return {key: [value] for key, value in self.values.items()}


class Report:
    def __init__(self):
        self.issues = []
        self.space_changes = Counter(cells=0, list_elements=0)
        self.issue_counts = Counter()
        self.sheets = {}
        self.columns = {}
        self.exclusions = {"worksheets": [], "columns": {}, "disabled_relations": [], "restricted_relations": []}

    def issue(self, code, location, **details):
        self.issue_counts[code] += 1
        self.issues.append({"code": code, **location, **details})


def column_keys(headers):
    counts = Counter(h for h in headers if isinstance(h, str) and h)
    reserved = set(counts)
    used = set()
    keys = []
    for i, header in enumerate(headers, 1):
        col = get_column_letter(i)
        if isinstance(header, str) and header and counts[header] == 1:
            key = header
        else:
            key = f"{header}__{col}" if isinstance(header, str) and header else f"column__{col}"
            while key in reserved or key in used:
                key += "_"
        used.add(key)
        keys.append(key)
    return keys


def name_list(value, location):
    if not isinstance(value, list) or any(not isinstance(item, str) or not item for item in value):
        raise ValueError(f"{location}: expected a list of non-empty strings")
    if len(set(value)) != len(value):
        raise ValueError(f"{location}: repeated names")
    return value


def active_mapping(mapping, report):
    """Select the mapped worksheets and restrict relations to retained targets."""
    excluded = set(name_list(mapping.get("excluded_worksheets", []), "excluded_worksheets"))
    configured = mapping["sheets"]
    selected = {}
    for sheet, spec in configured.items():
        if sheet in excluded:
            continue
        spec = dict(spec)
        columns = set(name_list(spec.get("excluded_columns", []), f"{sheet}.excluded_columns"))
        protected = set(spec.get("required", [])) | set(spec.get("concept_fields", []))
        protected.update(rule["field"] for rule in spec.get("relations", []))
        if spec.get("id_field"):
            protected.add(spec["id_field"])
        if columns & protected:
            raise ValueError(f"{sheet}: cannot exclude structural columns {sorted(columns & protected)}; revise the mapping first")
        relations = []
        for rule in spec.get("relations", []):
            targets = rule["targets"]
            unknown = set(targets) - set(configured) - excluded
            if unknown:
                raise ValueError(f"{sheet}: unmapped relation targets {sorted(unknown)}")
            remaining = [target for target in targets if target not in excluded]
            entry = {"sheet": sheet, "field": rule["field"], "label": rule["label"],
                     "excluded_targets": [target for target in targets if target in excluded]}
            if not remaining:
                report.exclusions["disabled_relations"].append(entry)
                continue
            if len(remaining) != len(targets):
                report.exclusions["restricted_relations"].append({**entry, "active_targets": remaining})
            relations.append({**rule, "targets": remaining,
                              "properties": [field for field in rule.get("properties", []) if field not in columns]})
        spec["relations"] = relations
        spec["deferred_fields"] = [field for field in spec.get("deferred_fields", []) if field not in columns]
        selected[sheet] = spec
    if not selected:
        raise ValueError("No mapped worksheets remain after exclusions")
    return {**mapping, "sheets": selected}


def read_workbook(path, mapping, report):
    cached = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        formulas = openpyxl.load_workbook(path, read_only=True, data_only=False)
        try:
            expected = set(mapping["sheets"])
            excluded = mapping.get("excluded_worksheets", [])
            for name in excluded:
                present = name in cached.sheetnames
                report.exclusions["worksheets"].append({"sheet": name, "present": present})
                if not present:
                    report.issue("excluded_worksheet_not_found", {"sheet": name})
            if expected - set(cached.sheetnames):
                raise ValueError(f"Missing sheets: {sorted(expected - set(cached.sheetnames))}")
            for name in cached.sheetnames:
                if name not in expected and name not in excluded:
                    report.issue("unmapped_sheet", {"sheet": name})
            tables = {}
            for name, spec in mapping["sheets"].items():
                pairs = zip_longest(cached[name].iter_rows(), formulas[name].iter_rows(), fillvalue=())
                heads, formula_heads = next(pairs, ((), ()))
                headers = [c.value for c in heads]
                records = []
                stats = Counter()
                missing = set(spec.get("required", [])) - set(h for h in headers if isinstance(h, str))
                if missing:
                    raise ValueError(f"{name}: missing columns {sorted(missing)}")
                ambiguous = [h for h in spec.get("required", []) if headers.count(h) > 1]
                if ambiguous:
                    raise ValueError(f"{name}: ambiguous required columns {ambiguous}")
                keys = column_keys(headers)
                excluded_headers = spec.get("excluded_columns", [])
                excluded_indices = {i for i, header in enumerate(headers, 1) if header in excluded_headers}
                report.exclusions["columns"][name] = [
                    {"header": header, "columns": [get_column_letter(i) for i in sorted(excluded_indices) if headers[i-1] == header]}
                    for header in excluded_headers
                ]
                for entry in report.exclusions["columns"][name]:
                    if not entry["columns"]:
                        report.issue("excluded_column_not_found", {"sheet": name, "field": entry["header"]})
                report.columns[name] = {get_column_letter(i): {"header": scalar(h) if not isinstance(h, str) else h, "property": k}
                                        for i, (h, k) in enumerate(zip(headers, keys), 1) if h is not None and i not in excluded_indices}
                for i, (h, k) in enumerate(zip(headers, keys), 1):
                    if i not in excluded_indices and h is not None and h != k:
                        report.issue("disambiguated_header", {"sheet": name, "cell": f"{get_column_letter(i)}1"}, header=h, property=k)
                for rownum, (data, original) in enumerate(pairs, 2):
                    active = any(c.value is not None for i, c in enumerate(data, 1) if i not in excluded_indices)
                    has_formula = any(c.data_type == "f" for i, c in enumerate(original, 1) if i not in excluded_indices)
                    stats["formulas"] += sum(c.data_type == "f" for i, c in enumerate(original, 1) if i not in excluded_indices)
                    if not active:
                        if has_formula:
                            stats["rows_with_only_blank_formula_results"] += 1
                        else:
                            stats["empty_rows"] += 1
                        continue
                    if len(data) > len(keys):
                        headers.extend([None] * (len(data) - len(keys)))
                        keys = column_keys(headers)
                    values, cells = {}, {}
                    for j, (cell, formula) in enumerate(zip_longest(data, original), 1):
                        if j in excluded_indices:
                            continue
                        value = cell.value if cell is not None else None
                        address = f"{get_column_letter(j)}{rownum}"
                        location = {"sheet": name, "row": rownum, "cell": address}
                        if formula is not None and formula.data_type == "f" and value is None:
                            stats["blank_formula_results_in_records"] += 1
                            report.issue_counts["blank_or_unavailable_formula_result"] += 1
                        if value is None:
                            continue
                        key = keys[j-1]
                        result = scalar(value)
                        if isinstance(value, str) and value != result:
                            report.space_changes["cells"] += 1
                        if cell.data_type == "e":
                            report.issue("excel_error_value", location)
                        if isinstance(value, (datetime, date, time, timedelta)):
                            report.issue("excel_temporal_serialization", location, excel_type=type(value).__name__)
                        if headers[j-1] is None or headers[j-1] == "":
                            report.columns[name][get_column_letter(j)] = {"header": headers[j-1], "property": key}
                            report.issue("unnamed_column", location, property=key)
                        values[key] = result
                        cells[key] = address
                    records.append(Record(name, spec["code"], rownum, values, cells))
                stats["records"] = len(records)
                report.sheets[name] = dict(stats)
                tables[name] = records
            return tables
        finally:
            formulas.close()
    finally:
        cached.close()


class Builder:
    def __init__(self, mapping, report, provenance=False):
        self.mapping = mapping
        self.report = report
        self.nodes = {}
        self.edges = []
        self.index = defaultdict(list)
        self.records = {}
        self.provenance = {"nodes": defaultdict(list), "edges": {}} if provenance else None

    def add_node(self, node_id, labels, properties, record, field=None, position=None):
        if node_id in self.nodes:
            raise ValueError(f"Duplicate technical node identifier: {node_id}")
        self.nodes[node_id] = {"id": node_id, "labels": labels, "properties": properties}
        self.note_node(node_id, record, field, position)

    def note_node(self, node_id, record, field=None, position=None):
        if self.provenance is not None:
            self.provenance["nodes"][node_id].append({**record.location(field), **({"position": position} if position is not None else {})})

    def add_edge(self, start, end, label, record, field, position=1, properties=None):
        edge_id = f"edge:{record.code}:{record.row}:{encoded(field)}:{position}:{label}"
        self.edges.append({"id": edge_id, "from": start, "to": end, "labels": [label], "properties": properties or {}})
        if self.provenance is not None:
            self.provenance["edges"][edge_id] = {**record.location(field), "position": position}

    def resolve(self, record, field, value, target_sheets, position=1):
        candidates = [node for sheet in target_sheets for node in self.index.get((sheet, value), [])] if usable_id(value) else []
        if len(candidates) == 1:
            return candidates[0]
        self.report.issue("ambiguous_reference" if candidates else "unresolved_reference",
                          record.location(field), position=position,
                          target_sheets=target_sheets, candidate_count=len(candidates))
        return None

    def tokens(self, record, field, multiple):
        value = record.values.get(field)
        if value is None or value == "":
            return []
        if not isinstance(value, str):
            self.report.issue("non_text_reference", record.location(field), value_type=type(value).__name__)
            return []
        parts = value.split("|") if multiple else [value]
        result = []
        for position, part in enumerate(parts, 1):
            token = part.strip(" ")
            if token != part:
                self.report.space_changes["list_elements"] += 1
            if not token:
                self.report.issue("empty_list_element", record.location(field), position=position)
            else:
                result.append((position, token))
        return result

    def build(self, tables):
        for sheet, spec in self.mapping["sheets"].items():
            records = tables[sheet]
            id_field = spec.get("id_field")
            kind = spec["kind"]
            counts = Counter(r.values.get(id_field) for r in records if usable_id(r.values.get(id_field))) if id_field else Counter()
            for r in records:
                source_id = r.values.get(id_field)
                if kind == "aggregation" and usable_id(source_id):
                    node_id = f"{spec['code']}:{encoded(source_id)}"
                    if node_id not in self.nodes:
                        self.add_node(node_id, spec["labels"], r.properties(), r)
                        self.index[(sheet, source_id)].append(node_id)
                    else:
                        props = self.nodes[node_id]["properties"]
                        for k, values in r.properties().items():
                            if k != id_field:
                                props.setdefault(k, []).extend(values)
                        self.note_node(node_id, r)
                else:
                    if id_field and usable_id(source_id) and counts[source_id] == 1:
                        node_id = f"{spec['code']}:{encoded(source_id)}"
                    else:
                        node_id = f"record:{spec['code']}:{r.row}"
                        if id_field:
                            self.report.issue("duplicate_id" if usable_id(source_id) else "missing_or_invalid_id",
                                              r.location(id_field))
                    self.add_node(node_id, spec["labels"], r.properties(), r)
                    if id_field and usable_id(source_id):
                        self.index[(sheet, source_id)].append(node_id)
                self.records[(sheet, r.row)] = node_id
        for sheet, spec in self.mapping["sheets"].items():
            for r in tables[sheet]:
                node_id = self.records[(sheet, r.row)]
                for rule in spec.get("relations", []):
                    field = rule["field"]
                    tokens = self.tokens(r, field, rule.get("multiple", False))
                    if not tokens and spec["kind"] == "form":
                        self.report.issue("missing_form_reference", r.location(field))
                    singular = len(tokens) == 1 and (not rule.get("multiple") or "|" not in r.values[field])
                    for pos, token in tokens:
                        target = self.resolve(r, field, token, rule["targets"], pos)
                        if target is None:
                            continue
                        props = {}
                        # Companion values apply only when the source reference is singular.
                        if singular:
                            props = {key: [r.values[key]] for key in rule.get("properties", []) if key in r.values}
                        elif any(k in r.values for k in rule.get("properties", [])) and pos == tokens[0][0]:
                            self.report.issue("unassigned_relation_properties", r.location(field), properties=rule["properties"])
                        start, end = (target, node_id) if rule.get("reverse") else (node_id, target)
                        self.add_edge(start, end, rule["label"], r, field, pos, props)
                for field in spec.get("concept_fields", []):
                    for pos, value in self.tokens(r, field, True):
                        concept_id = f"concept:{encoded(value)}"
                        if concept_id not in self.nodes:
                            self.add_node(concept_id, ["Concept"], {"label": [value]}, r, field, pos)
                        else:
                            self.note_node(concept_id, r, field, pos)
                        self.add_edge(node_id, concept_id, "SUBJECT", r, field, pos)
                for field in spec.get("deferred_fields", []):
                    if r.values.get(field) not in (None, ""):
                        self.report.issue("unmapped_reference_semantics", r.location(field))
        return {"nodes": list(self.nodes.values()), "edges": self.edges}


def validate_graph(graph):
    ids = set()
    edge_ids = set()
    for element in graph["nodes"] + graph["edges"]:
        node = "from" not in element
        expected = {"id", "labels", "properties"} | (set() if node else {"from", "to"})
        if set(element) != expected or not isinstance(element["id"], str) or not element["id"]:
            raise ValueError("Invalid graph element structure")
        target_set = ids if node else edge_ids
        if element["id"] in target_set:
            raise ValueError(f"Repeated graph identifier: {element['id']}")
        target_set.add(element["id"])
        labels = element["labels"]
        if not labels or any(not isinstance(l, str) or not l for l in labels) or len(set(labels)) != len(labels):
            raise ValueError(f"Invalid labels: {element['id']}")
        for key, values in element["properties"].items():
            if not isinstance(key, str) or not key or not isinstance(values, list) or not values:
                raise ValueError(f"Invalid property: {key}")
            for value in values:
                if type(value) not in (str, bool, int, float) or (type(value) is float and not math.isfinite(value)):
                    raise ValueError(f"Invalid scalar property: {key}")
        if not node and (element["from"] not in ids or element["to"] not in ids):
            raise ValueError(f"Dangling edge: {element['id']}")


def export_csv(graph, output):
    for collection, fields in (("nodes", ["id", "labels", "properties"]), ("edges", ["id", "from", "to", "labels", "properties"])):
        with (output / f"{collection}.csv").open("w", encoding="utf-8", newline="") as stream:
            writer = csv.DictWriter(stream, fieldnames=fields)
            writer.writeheader()
            for item in graph[collection]:
                writer.writerow({**item, "labels": compact(item["labels"]), "properties": compact(item["properties"])})


def export_graphml(graph, path):
    ns = "http://graphml.graphdrawing.org/xmlns"
    ET.register_namespace("", ns)
    tag = lambda name: f"{{{ns}}}{name}"
    root = ET.Element(tag("graphml"))
    keys = {}
    for collection, scope in (("nodes", "node"), ("edges", "edge")):
        names = sorted({key for item in graph[collection] for key in item["properties"]})
        for name in ["pg_id", "labels"] + [f"p:{key}" for key in names]:
            kid = f"k{len(keys)}"
            keys[(scope, name)] = kid
            ET.SubElement(root, tag("key"), {"id": kid, "for": scope, "attr.name": name, "attr.type": "string"})
    g = ET.SubElement(root, tag("graph"), {"id": "OPUS", "edgedefault": "directed"})
    local_ids = {item["id"]: f"n{i}" for i, item in enumerate(graph["nodes"])}
    for collection, scope in (("nodes", "node"), ("edges", "edge")):
        for i, item in enumerate(graph[collection]):
            attrs = {"id": local_ids[item["id"]] if scope == "node" else f"e{i}"}
            if scope == "edge":
                attrs.update(source=local_ids[item["from"]], target=local_ids[item["to"]])
            elem = ET.SubElement(g, tag(scope), attrs)
            for key, value in [("pg_id", item["id"]), ("labels", item["labels"])] + [(f"p:{k}", v) for k, v in item["properties"].items()]:
                # ASCII escapes also make arbitrary source control characters safe in XML.
                ET.SubElement(elem, tag("data"), {"key": keys[(scope, key)]}).text = json.dumps(value, ensure_ascii=True, allow_nan=False, separators=(",", ":"))
    ET.ElementTree(root).write(path, encoding="utf-8", xml_declaration=True)


def convert(source, output, mapping_path=ROOT / "mapping.json", formats=(), provenance=False):
    source, output, mapping_path = Path(source), Path(output), Path(mapping_path)
    source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    mapping_bytes = mapping_path.read_bytes()
    mapping = json.loads(mapping_bytes)
    report = Report()
    mapping = active_mapping(mapping, report)
    tables = read_workbook(source, mapping, report)
    builder = Builder(mapping, report, provenance)
    graph = builder.build(tables)
    validate_graph(graph)
    if hashlib.sha256(source.read_bytes()).hexdigest() != source_hash:
        raise ValueError("Input workbook changed during conversion")
    # Do not silently leave optional files from an earlier, differently filtered export.
    optional = {"nodes.csv": "csv" in formats, "edges.csv": "csv" in formats,
                "opus_lpg.graphml": "graphml" in formats, "provenance.json": provenance}
    stale = [name for name, enabled in optional.items() if not enabled and (output / name).exists()]
    if stale:
        raise ValueError(f"Output contains previous optional exports {stale}; use a fresh directory or enable those exports")
    output.mkdir(parents=True, exist_ok=True)
    graph_path = output / "opus_lpg.json"
    # Compact element-per-line layout keeps large files readable without excessive indentation.
    with graph_path.open("w", encoding="utf-8", newline="\n") as stream:
        stream.write('{\n  "nodes": [\n')
        for i, node in enumerate(graph["nodes"]):
            stream.write("    " + compact(node) + ("," if i+1 < len(graph["nodes"]) else "") + "\n")
        stream.write('  ],\n  "edges": [\n')
        for i, edge in enumerate(graph["edges"]):
            stream.write("    " + compact(edge) + ("," if i+1 < len(graph["edges"]) else "") + "\n")
        stream.write("  ]\n}\n")
    if "csv" in formats:
        export_csv(graph, output)
    if "graphml" in formats:
        export_graphml(graph, output / "opus_lpg.graphml")
    if provenance:
        write_json(output / "provenance.json", builder.provenance)
    summary = {
        "converter_version": VERSION, "mapping_version": mapping["version"],
        "created_utc": datetime.now(timezone.utc).isoformat(),
        "source": {"name": source.name, "sha256": source_hash},
        "mapping_sha256": hashlib.sha256(mapping_bytes).hexdigest(),
        "graph": {"nodes": len(graph["nodes"]), "edges": len(graph["edges"]),
                  "sha256": hashlib.sha256(graph_path.read_bytes()).hexdigest(),
                  "bytes": graph_path.stat().st_size,
                  "node_labels": dict(Counter(l for n in graph["nodes"] for l in n["labels"])),
                  "edge_labels": dict(Counter(l for e in graph["edges"] for l in e["labels"]))},
        "sheets": report.sheets, "columns": report.columns, "exclusions": report.exclusions,
        "issue_counts": dict(report.issue_counts),
        "issues": report.issues,
        "space_changes": {**report.space_changes, "total": sum(report.space_changes.values())},
    }
    write_json(output / "conversion_report.json", summary)
    return summary


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="OPUS XLSX workbook")
    parser.add_argument("--output", type=Path, default=Path("output"))
    parser.add_argument("--mapping", type=Path, default=ROOT / "mapping.json")
    parser.add_argument("--formats", nargs="+", choices=["pg-json", "graphml", "csv"], default=["pg-json"], help="PG-JSON is always written")
    parser.add_argument("--provenance", action="store_true", help="Write the optional source-location index")
    args = parser.parse_args(argv)
    try:
        report = convert(args.source, args.output, args.mapping, args.formats, args.provenance)
    except (OSError, ValueError, KeyError) as exc:
        print(f"Conversion failed: {exc}", file=sys.stderr)
        return 1
    print(f"Nodes: {report['graph']['nodes']}; edges: {report['graph']['edges']}")
    print(f"Report: {args.output / 'conversion_report.json'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
