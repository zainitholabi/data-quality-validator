#!/usr/bin/env python3
"""Validate a CSV file against declarative JSON rules.

Produces a formatted Excel exception report and a pipeline-friendly exit code:
  0 = clean, no violations
  1 = violations found (report written)
  2 = input or rules error (validation could not run)

Usage:
  python validate.py [--input CSV] [--rules JSON] [--output XLSX]
"""

import argparse
import csv
import hashlib
import json
import operator
import sys
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OPERATORS = {"<": operator.lt, "<=": operator.le, ">": operator.gt,
             ">=": operator.ge, "==": operator.eq, "!=": operator.ne}
KNOWN_TYPES = {"string", "number", "integer", "date"}


class InputError(Exception):
    """Raised when validation cannot run at all (exit code 2)."""


def load_rules(path):
    try:
        rules = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise InputError(f"cannot read rules file {path}: {exc}") from exc
    if not isinstance(rules.get("columns"), dict) or not rules["columns"]:
        raise InputError("rules file must define a non-empty 'columns' object")
    for column, spec in rules["columns"].items():
        if not isinstance(spec, dict):
            raise InputError(f"rules for column '{column}' must be an object")
        if spec.get("type", "string") not in KNOWN_TYPES:
            raise InputError(f"column '{column}': unknown type {spec.get('type')!r}")
        if "min" in spec and "max" in spec and spec["min"] > spec["max"]:
            raise InputError(f"column '{column}': min is greater than max")
    for rule in rules.get("cross_field", []):
        for key in ("name", "left", "operator", "right"):
            if key not in rule:
                raise InputError(f"cross_field rule missing '{key}': {rule}")
        if rule["operator"] not in OPERATORS:
            raise InputError(f"cross_field '{rule['name']}': bad operator {rule['operator']!r}")
        for side in ("left", "right"):
            if rule[side] not in rules["columns"]:
                raise InputError(f"cross_field '{rule['name']}': unknown column {rule[side]!r}")
    return rules


def load_csv(path, rules):
    try:
        with open(path, newline="", encoding="utf-8-sig") as handle:
            reader = csv.DictReader(handle)
            if reader.fieldnames is None:
                raise InputError(f"input file {path} has no header row")
            rows = list(reader)
    except OSError as exc:
        raise InputError(f"cannot read input file {path}: {exc}") from exc
    required = [c for c, s in rules["columns"].items() if s.get("required")]
    missing = [c for c in required if c not in reader.fieldnames]
    if missing:
        raise InputError(f"input is missing required column(s): {', '.join(missing)}")
    return rows


def parse_number(value):
    return float(value.replace(",", ""))


def parse_typed(value, spec):
    """Parse a cell per its declared type.
    Return (number_or_None, error_message_or_None)."""
    kind = spec.get("type", "string")
    if kind == "number":
        try:
            return parse_number(value), None
        except ValueError:
            return None, f"expected a number, got {value!r}"
    if kind == "integer":
        try:
            return int(value), None
        except ValueError:
            return None, f"expected an integer, got {value!r}"
    if kind == "date":
        fmt = spec.get("format", "%Y-%m-%d")
        try:
            datetime.strptime(value, fmt)
        except ValueError:
            return None, f"expected a date matching {fmt}, got {value!r}"
    return None, None


def validate(rows, rules):
    """Return (violations, checks_per_rule). Each violation is a dict with
    row (CSV line number, header = 1), column, rule, value, message."""
    violations = []
    checks = Counter()
    seen = {c: {} for c, s in rules["columns"].items() if s.get("unique")}

    def flag(line, column, rule, value, message):
        violations.append({"row": line, "column": column, "rule": rule,
                           "value": value, "message": message})

    for index, row in enumerate(rows):
        line = index + 2  # header is line 1
        for column, spec in rules["columns"].items():
            value = (row.get(column) or "").strip()
            if spec.get("non_empty"):
                checks[f"{column}.non_empty"] += 1
                if not value:
                    flag(line, column, f"{column}.non_empty", value, "value is empty")
                    continue  # empty cells skip the remaining checks for this column
            if not value:
                continue
            if spec.get("type", "string") != "string":
                checks[f"{column}.type"] += 1
                number, error = parse_typed(value, spec)
                if error:
                    flag(line, column, f"{column}.type", value, error)
                    continue
                if number is not None and ("min" in spec or "max" in spec):
                    checks[f"{column}.range"] += 1
                    if "min" in spec and number < spec["min"]:
                        flag(line, column, f"{column}.range", value,
                             f"{number:g} is below minimum {spec['min']:g}")
                    elif "max" in spec and number > spec["max"]:
                        flag(line, column, f"{column}.range", value,
                             f"{number:g} is above maximum {spec['max']:g}")
            if "allowed_values" in spec:
                checks[f"{column}.allowed_values"] += 1
                if value not in spec["allowed_values"]:
                    flag(line, column, f"{column}.allowed_values", value,
                         f"{value!r} is not one of {spec['allowed_values']}")
            if column in seen:
                checks[f"{column}.unique"] += 1
                if value in seen[column]:
                    flag(line, column, f"{column}.unique", value,
                         f"duplicate of line {seen[column][value]}")
                else:
                    seen[column][value] = line
        for rule in rules.get("cross_field", []):
            left_raw = (row.get(rule["left"]) or "").strip()
            right_raw = (row.get(rule["right"]) or "").strip()
            try:
                left, right = parse_number(left_raw), parse_number(right_raw)
            except ValueError:
                continue  # non-numeric cells already flagged by their type rule
            checks[rule["name"]] += 1
            if not OPERATORS[rule["operator"]](left, right):
                flag(line, f"{rule['left']} / {rule['right']}", rule["name"],
                     f"{left_raw} / {right_raw}",
                     f"{rule['left']} ({left:g}) must be {rule['operator']} "
                     f"{rule['right']} ({right:g})")
    return violations, checks


HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
FAIL_FILL = PatternFill("solid", fgColor="FCE4E4")
PASS_FILL = PatternFill("solid", fgColor="E2EFDA")


def style_header(sheet, row, width):
    for col in range(1, width + 1):
        cell = sheet.cell(row=row, column=col)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="center")


def write_report(path, rows, violations, checks, audit):
    by_rule = Counter(v["rule"] for v in violations)
    workbook = Workbook()

    summary = workbook.active
    summary.title = "Summary"
    summary["A1"] = "Data Quality Validation Report"
    summary["A1"].font = TITLE_FONT
    summary["A2"] = (f"Rows checked: {len(rows)}   |   Total violations: {len(violations)}"
                     f"   |   Result: {'FAIL' if violations else 'PASS'}")
    headers = ["Rule", "Checks", "Violations", "Error rate", "Status"]
    summary.append([])
    summary.append(headers)
    style_header(summary, 4, len(headers))
    for rule in sorted(checks):
        count = by_rule.get(rule, 0)
        rate = count / checks[rule] if checks[rule] else 0
        summary.append([rule, checks[rule], count, rate,
                        "FAIL" if count else "PASS"])
        row = summary.max_row
        summary.cell(row=row, column=4).number_format = "0.0%"
        fill = FAIL_FILL if count else PASS_FILL
        for col in range(1, len(headers) + 1):
            summary.cell(row=row, column=col).fill = fill
    for col, width in enumerate([32, 12, 14, 14, 12], start=1):
        summary.column_dimensions[get_column_letter(col)].width = width
    summary.freeze_panes = "A5"

    exceptions = workbook.create_sheet("Exceptions")
    headers = ["CSV line", "Column", "Rule", "Value", "Message"]
    exceptions.append(headers)
    style_header(exceptions, 1, len(headers))
    for v in sorted(violations, key=lambda v: (v["row"], v["rule"])):
        exceptions.append([v["row"], v["column"], v["rule"], v["value"], v["message"]])
    for col, width in enumerate([12, 24, 30, 24, 60], start=1):
        exceptions.column_dimensions[get_column_letter(col)].width = width
    exceptions.freeze_panes = "A2"
    exceptions.auto_filter.ref = f"A1:E{exceptions.max_row}"

    log = workbook.create_sheet("Audit_Log")
    log.append(["Key", "Value"])
    style_header(log, 1, 2)
    for key, value in audit.items():
        log.append([key, value])
    log.column_dimensions["A"].width = 24
    log.column_dimensions["B"].width = 90

    Path(path).parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def run_id(input_path, rules_path):
    digest = hashlib.sha256()
    for path in (input_path, rules_path):
        digest.update(Path(path).read_bytes())
    return digest.hexdigest()[:12]


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default="data/sample_transactions.csv")
    parser.add_argument("--rules", default="rules.json")
    parser.add_argument("--output", default="output/validation_report.xlsx")
    args = parser.parse_args(argv)

    try:
        rules = load_rules(args.rules)
        rows = load_csv(args.input, rules)
    except InputError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    violations, checks = validate(rows, rules)
    exit_code = 1 if violations else 0
    audit = {
        "run_id": run_id(args.input, args.rules),
        "generated_at_utc": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "input_file": args.input,
        "rules_file": args.rules,
        "rows_checked": len(rows),
        "rules_evaluated": len(checks),
        "total_violations": len(violations),
        "violations_by_rule": json.dumps(dict(sorted(Counter(
            v["rule"] for v in violations).items()))),
        "exit_code": exit_code,
    }
    write_report(args.output, rows, violations, checks, audit)

    print(f"Checked {len(rows)} rows against {len(checks)} rules: "
          f"{len(violations)} violation(s).")
    for rule, count in sorted(Counter(v["rule"] for v in violations).items()):
        print(f"  {rule}: {count}")
    print(f"Report written to {args.output}")
    print("Result: " + ("FAIL (violations found)" if violations else "PASS (clean)"))
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
