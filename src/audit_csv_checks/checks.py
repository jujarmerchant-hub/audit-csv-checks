"""Validation of normalized financial data; never modifies input files."""
from collections import defaultdict
from dataclasses import dataclass, asdict
from decimal import Decimal, InvalidOperation, localcontext
import csv

@dataclass(frozen=True)
class Finding:
    code: str
    row: int | None
    detail: str


def load_rows(path, required):
    with open(path, encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file, strict=True)
        headers = reader.fieldnames or []
        if len(set(headers)) != len(headers):
            raise ValueError("Duplicate column headers")
        missing = set(required) - set(headers)
        if missing:
            raise ValueError("Missing columns: " + ", ".join(sorted(missing)))
        for number, row in enumerate(reader, 2):
            if None in row or any(value is None for value in row.values()):
                raise ValueError(f"Record {number}: incorrect number of fields")
            yield number, {key: value.strip() for key, value in row.items()}


def amount(raw):
    try:
        value = Decimal(raw)
        if not value.is_finite() or value < 0 or value > Decimal("1e18") or value.as_tuple().exponent < -6:
            raise ValueError("Expected a finite nonnegative amount <= 10^18 with up to six decimals")
        return value
    except InvalidOperation as exc:
        raise ValueError("Invalid decimal amount") from exc


def report(kind, records, findings, **metrics):
    return {"check": kind, "records": records, "passed": not findings,
            "findings": [asdict(f) for f in findings], "metrics": metrics}


def journal(path):
    findings, totals, seen, invalid = [], defaultdict(lambda: [Decimal(0), Decimal(0)]), set(), set()
    count = 0
    with localcontext() as ctx:
        ctx.prec = 60
        for number, row in load_rows(path, ("entry_id", "line_id", "account", "debit", "credit")):
            count += 1
            key = (row["entry_id"], row["line_id"])
            if not all(row[k] for k in ("entry_id", "line_id", "account")):
                findings.append(Finding("MISSING_ID", number, "Entry, line and account are required"))
                invalid.add(row["entry_id"])
                continue
            if key in seen:
                findings.append(Finding("DUPLICATE_LINE", number, "Duplicate entry/line identifier"))
                invalid.add(row["entry_id"])
                continue
            seen.add(key)
            try:
                debit, credit = amount(row["debit"]), amount(row["credit"])
            except ValueError as exc:
                findings.append(Finding("INVALID_AMOUNT", number, str(exc)))
                invalid.add(row["entry_id"])
                continue
            if (debit > 0 and credit > 0) or (debit == 0 and credit == 0):
                findings.append(Finding("INVALID_SIDES", number, "Exactly one side must be positive"))
                invalid.add(row["entry_id"])
                continue
            totals[row["entry_id"]][0] += debit
            totals[row["entry_id"]][1] += credit
        for entry_id, (debit, credit) in sorted(totals.items()):
            if entry_id not in invalid and debit != credit:
                findings.append(Finding("UNBALANCED_ENTRY", None, f"Entry {entry_id}: debit minus credit = {debit-credit}"))
    if not count:
        findings.append(Finding("EMPTY_FILE", None, "No data records"))
    return report("journal", count, findings, entries_checked=len(set(totals)-invalid), entries_skipped=len(invalid))


def trial_balance(path):
    findings, seen = [], set()
    debit_total = credit_total = Decimal(0)
    count = 0
    with localcontext() as ctx:
        ctx.prec = 60
        for number, row in load_rows(path, ("account", "debit", "credit")):
            count += 1
            if not row["account"]:
                findings.append(Finding("MISSING_ACCOUNT", number, "Account is required"))
                continue
            if row["account"] in seen:
                findings.append(Finding("DUPLICATE_ACCOUNT", number, "Account appears more than once"))
                continue
            seen.add(row["account"])
            try:
                debit, credit = amount(row["debit"]), amount(row["credit"])
            except ValueError as exc:
                findings.append(Finding("INVALID_AMOUNT", number, str(exc)))
                continue
            if debit and credit:
                findings.append(Finding("INVALID_SIDES", number, "Net trial balance must use only one side"))
                continue
            debit_total += debit
            credit_total += credit
        if not findings and debit_total != credit_total:
            findings.append(Finding("UNBALANCED_TB", None, f"Debit minus credit = {debit_total-credit_total}"))
    if not count:
        findings.append(Finding("EMPTY_FILE", None, "No data records"))
    return report("trial-balance", count, findings, accepted_debit=str(debit_total), accepted_credit=str(credit_total))


def reconcile(left, right):
    """Match by unique transaction ID and compare exact nonnegative amounts."""
    findings = []
    def read(path, side):
        values, duplicates = {}, set()
        count = 0
        for number, row in load_rows(path, ("transaction_id", "amount")):
            count += 1
            key = row["transaction_id"]
            if not key:
                findings.append(Finding("MISSING_ID", number, f"{side}: missing transaction ID"))
                continue
            if key in values or key in duplicates:
                duplicates.add(key)
                values.pop(key, None)
                findings.append(Finding("DUPLICATE_ID", number, f"{side}: repeated transaction ID"))
                continue
            try:
                values[key] = amount(row["amount"])
            except ValueError as exc:
                duplicates.add(key)
                findings.append(Finding("INVALID_AMOUNT", number, f"{side}: {exc}"))
        if not count:
            findings.append(Finding("EMPTY_FILE", None, f"{side}: no data records"))
        return values, duplicates, count
    a, bad_a, count_a = read(left, "left")
    b, bad_b, count_b = read(right, "right")
    matched = 0
    for key in sorted((a.keys() | b.keys()) - bad_a - bad_b):
        if key not in a:
            findings.append(Finding("ONLY_RIGHT", None, f"Transaction {key}"))
        elif key not in b:
            findings.append(Finding("ONLY_LEFT", None, f"Transaction {key}"))
        elif a[key] != b[key]:
            findings.append(Finding("AMOUNT_MISMATCH", None, f"Transaction {key}"))
        else:
            matched += 1
    return report("reconcile", count_a+count_b, findings, matched=matched, left_records=count_a, right_records=count_b)
