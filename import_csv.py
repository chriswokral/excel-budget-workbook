#!/usr/bin/env python3
"""Import bank-style CSV exports, categorise transactions, and build a validation report."""

from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

ISSUE_DUPLICATE = "duplicate"
ISSUE_BAD_DATE = "bad_date"
ISSUE_BAD_AMOUNT = "bad_amount"
ISSUE_UNCATEGORISED = "uncategorised"
ISSUE_FUTURE_DATE = "future_date"

REQUIRED_COLUMNS = ("Date", "Description", "Amount", "Account")


@dataclass
class CategoryRule:
    pattern: str
    category: str
    kind: str


@dataclass
class ParsedRow:
    source_line: int
    row_index: int
    raw_date: str
    raw_amount: str
    description: str
    account: str
    tx_date: date | None = None
    amount: Decimal | None = None
    category: str | None = None
    kind: str | None = None
    issues: list[str] = field(default_factory=list)


@dataclass
class ImportReport:
    rows: list[ParsedRow]
    issue_counts: dict[str, int]
    issue_rows: dict[str, list[int]]

    def to_dict(self) -> dict[str, object]:
        return {
            "issue_counts": self.issue_counts,
            "issue_rows": self.issue_rows,
            "row_count": len(self.rows),
            "transaction_count": sum(
                1 for r in self.rows if r.tx_date is not None and r.amount is not None and r.kind
            ),
        }

    def print_summary(self) -> None:
        print(json.dumps(self.to_dict(), indent=2))


def load_category_rules(path: Path) -> list[CategoryRule]:
    rules: list[CategoryRule] = []
    with path.open(newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            pattern = (row.get("pattern") or "").strip()
            category = (row.get("category") or "").strip()
            kind = (row.get("kind") or "").strip()
            if pattern:
                rules.append(CategoryRule(pattern=pattern.lower(), category=category, kind=kind))
    return rules


_ISO_DATE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
_SLASH_DATE = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")


def parse_date(raw: str) -> date | None:
    text = raw.strip()
    if not text:
        return None
    m = _ISO_DATE.match(text)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = _SLASH_DATE.match(text)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def parse_amount(raw: str) -> Decimal | None:
    text = raw.strip()
    if not text:
        return None
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    elif text.startswith("-"):
        negative = True
        text = text[1:].strip()
    text = text.replace(",", ".")
    if text.count(".") > 1:
        parts = text.split(".")
        text = "".join(parts[:-1]) + "." + parts[-1]
    try:
        value = Decimal(text).quantize(Decimal("0.01"))
    except InvalidOperation:
        return None
    if negative:
        value = -value
    return value


def categorise(description: str, rules: list[CategoryRule]) -> tuple[str | None, str | None]:
    lower = description.lower()
    for rule in rules:
        if rule.pattern in lower:
            return rule.category, rule.kind
    return None, None


def counts_as_spending(kind: str | None) -> str:
    return "Y" if kind == "Expense" else "N"


def import_bank_csv(
    csv_path: Path,
    rules_path: Path,
    *,
    as_of: date | None = None,
) -> tuple[list[dict[str, object]], ImportReport]:
    """Read a bank CSV and return transaction dicts plus a validation report."""
    today = as_of or date.today()
    rules = load_category_rules(rules_path)
    parsed: list[ParsedRow] = []

    with csv_path.open(newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        missing = [c for c in REQUIRED_COLUMNS if c not in (reader.fieldnames or [])]
        if missing:
            raise ValueError(f"CSV missing columns: {', '.join(missing)}")

        for line_no, row in enumerate(reader, start=2):
            raw_date = row.get("Date", "")
            raw_amount = row.get("Amount", "")
            description = (row.get("Description") or "").strip()
            account = (row.get("Account") or "").strip()
            if not description and not raw_date and not raw_amount:
                continue
            pr = ParsedRow(
                source_line=line_no,
                row_index=len(parsed) + 1,
                raw_date=raw_date,
                raw_amount=raw_amount,
                description=description,
                account=account,
            )
            pr.tx_date = parse_date(raw_date)
            if pr.tx_date is None and raw_date.strip():
                pr.issues.append(ISSUE_BAD_DATE)
            elif pr.tx_date is not None and pr.tx_date > today:
                pr.issues.append(ISSUE_FUTURE_DATE)

            pr.amount = parse_amount(raw_amount)
            if pr.amount is None and raw_amount.strip():
                pr.issues.append(ISSUE_BAD_AMOUNT)

            cat, kind = categorise(description, rules)
            pr.category = cat
            pr.kind = kind
            if cat is None and description:
                pr.issues.append(ISSUE_UNCATEGORISED)

            parsed.append(pr)

    sig: dict[tuple[str, str, str], list[int]] = {}
    for pr in parsed:
        if pr.tx_date is None or pr.amount is None:
            continue
        key = (pr.tx_date.isoformat(), str(pr.amount), pr.description.lower())
        sig.setdefault(key, []).append(pr.row_index)

    for indices in sig.values():
        if len(indices) > 1:
            for idx in indices:
                parsed[idx - 1].issues.append(ISSUE_DUPLICATE)

    issue_rows: dict[str, list[int]] = {k: [] for k in (
        ISSUE_DUPLICATE, ISSUE_BAD_DATE, ISSUE_BAD_AMOUNT, ISSUE_UNCATEGORISED, ISSUE_FUTURE_DATE
    )}
    issue_counts = {k: 0 for k in issue_rows}
    for pr in parsed:
        seen: set[str] = set()
        for issue in pr.issues:
            if issue not in seen:
                seen.add(issue)
                issue_counts[issue] += 1
                issue_rows[issue].append(pr.row_index)

    report = ImportReport(rows=parsed, issue_counts=issue_counts, issue_rows=issue_rows)

    transactions: list[dict[str, object]] = []
    for pr in parsed:
        if pr.tx_date is None or pr.amount is None or not pr.kind or not pr.category:
            continue
        transactions.append(
            {
                "d": pr.tx_date,
                "acct": pr.account,
                "kind": pr.kind,
                "cat": pr.category,
                "amt": float(pr.amount),
                "memo": pr.description,
            }
        )

    transactions.sort(key=lambda t: (t["d"], t["acct"], t["memo"]))
    return transactions, report