"""Reconcile two read-only cash workbooks and create a separate Excel report."""

from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile


FOLDER = Path(__file__).resolve().parent
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
WINDOW = 3


@dataclass(frozen=True)
class Entry:
    source: str
    row: int
    day: date
    ref: str
    description: str
    amount: Decimal  # Positive for receipts, negative for payments.

    @property
    def direction(self):
        return "receipt" if self.amount > 0 else "payment"

    @property
    def location(self):
        return f"{self.source} row {self.row}"


def cell_values(row, strings):
    """Handle both sequential cells and Excel's explicit addresses (e.g. D12)."""
    values = [""] * 6
    column = 0
    for cell in row.findall(NS + "c"):
        address = cell.get("r")
        if address:
            letters = address.rstrip("0123456789")
            column = ord(letters) - ord("A") if len(letters) == 1 else 6
        if column >= 6:
            break
        kind = cell.get("t")
        value = cell.findtext(NS + "v", "")
        if kind == "inlineStr":
            value = "".join(cell.itertext())
        elif kind == "s":
            value = strings[int(value)]
        elif kind == "e" or (cell.find(NS + "f") is not None and not value):
            raise ValueError("Excel error or formula without a saved value")
        values[column] = value.strip()
        column += 1
    return values


def read_entries(filename, source):
    entries = []
    with ZipFile(FOLDER / filename, "r") as book:
        strings = []
        if "xl/sharedStrings.xml" in book.namelist():
            table = ET.fromstring(book.read("xl/sharedStrings.xml"))
            strings = ["".join(item.itertext()) for item in table]
        sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
        properties = ET.fromstring(book.read("xl/workbook.xml")).find(NS + "workbookPr")
        epoch = date(1899, 12, 30)
        if properties is not None and properties.get("date1904") in ("1", "true"):
            epoch = date(1904, 1, 1)

    found_header = False
    balances = {}
    for number, row in enumerate(sheet.iter(NS + "row"), 1):
        line = int(row.get("r", number))
        try:
            values = cell_values(row, strings)
            if not found_header:
                found_header = [v.lower() for v in values] == [
                    "date", "reference", "description", "receipts", "payments", "balance"]
                continue
            raw_date, ref, description, received, paid, balance = values
            if not any(values):
                continue
            if not ref and description.lower() in {
                    "opening balance", "closing balance", "totals and closing balance"}:
                key = "opening" if description.lower().startswith("opening") else "closing"
                if key in balances or not Decimal(balance).is_finite():
                    raise ValueError(f"invalid or repeated {key} balance")
                balances[key] = Decimal(balance)
                continue
            if "-" in raw_date:
                day = date.fromisoformat(raw_date.split("T")[0])
            else:
                day = epoch + timedelta(days=int(Decimal(raw_date)))
            receipt, payment = Decimal(received or "0"), Decimal(paid or "0")
            for amount in (receipt, payment):
                if not amount.is_finite() or amount < 0 or amount != amount.quantize(Decimal(".01")):
                    raise ValueError("expected a non-negative CAD value in dollars and cents")
            if bool(receipt) == bool(payment):
                raise ValueError("expected either a receipt or a payment")
            entries.append(Entry(source, line, day, ref.upper(), description, receipt - payment))
        except (ValueError, InvalidOperation, IndexError, OverflowError) as error:
            raise ValueError(f"{filename}, row {line}: {error}") from error
    if not found_header:
        raise ValueError(f"{filename}: expected transaction headings on the first worksheet")
    if len(balances) != 2:
        raise ValueError(f"{filename}: missing opening or closing balance")
    return entries, balances


def close_dates(a, b):
    return abs((a.day - b.day).days) <= WINDOW


def reconcile(bank, ledger):
    rows = bank + ledger
    candidates = {entry: [] for entry in rows}
    duplicates = {entry: [] for entry in rows}
    for entry in rows:
        own, other = (bank, ledger) if entry.source == "Bank" else (ledger, bank)
        if not entry.ref:
            continue
        # Equal signed amounts also require the same cash direction.
        candidates[entry] = [x for x in other if x.ref == entry.ref
                             and x.amount == entry.amount and close_dates(entry, x)]
        duplicates[entry] = [x for x in own if x != entry and x.ref == entry.ref
                             and x.amount == entry.amount and close_dates(entry, x)]

    # Only accept a pair when each side has exactly one possible counterpart.
    matched = set()
    for entry in bank:
        options = candidates[entry]
        if len(options) == 1 and len(candidates[options[0]]) == 1:
            matched.update((entry, options[0]))
    return matched, candidates, duplicates


def locations(entries):
    return ", ".join(x.location for x in entries)


def explain(entry, other, matched, candidates, duplicates):
    if not entry.ref:
        return "Missing reference"
    if candidates[entry]:
        return "Ambiguous match involving " + locations(candidates[entry])
    related = [x for x in other if x.ref == entry.ref]
    if related:
        possible = [x for x in related if x not in matched
                    and x.direction == entry.direction and close_dates(entry, x)]
        if len(possible) == 1:
            x = possible[0]
            difference = abs(x.amount - entry.amount)
            return f"Possible amount discrepancy of ${difference:,.2f} with {x.location}"
        if possible:
            return "Ambiguous amounts for " + locations(possible)
        return "Check date, direction or already matched reference against " + locations(related)
    if duplicates[entry]:
        return "Repeated entry without a counterpart"
    text = entry.description.lower()
    if entry.source == "Ledger":
        if entry.amount > 0:
            return "Possible deposit in transit"
        if entry.ref.startswith(("CHQ", "CHK")) or "cheque" in text:
            return "Possible outstanding cheque"
    elif entry.amount < 0 and (entry.ref.startswith("FEE") or
                               re.search(r"\b(fees?|service charge|bank charge)\b", text)):
        return "Possible unrecorded bank fee"
    return "No corresponding reference"


def main():
    bank, bank_bal = read_entries("bank_statement.xlsx", "Bank")
    ledger, ledger_bal = read_entries("general_ledger.xlsx", "Ledger")
    matched, candidates, duplicates = reconcile(bank, ledger)
    print("CASH RECONCILIATION (CAD)")
    print(f"Matched pairs: {len(matched) // 2}")
    for name, rows in [("Bank", bank), ("Ledger", ledger), ("Combined", bank + ledger)]:
        count = sum(x in matched for x in rows)
        rate = f"{count / len(rows):.2%}" if rows else "N/A"
        print(f"{name}: {len(rows)} rows | {count} matched | "
              f"{len(rows) - count} unmatched | {rate} matched")

    print("\nMANUAL REVIEW - potential duplicates are not confirmed errors")
    for entry in bank + ledger:
        notes = []
        if entry not in matched:
            other = ledger if entry.source == "Bank" else bank
            notes.append(explain(entry, other, matched, candidates, duplicates))
        if duplicates[entry]:
            notes.append("Potential duplicate of " + locations(duplicates[entry]))
        if notes:
            status = "Matched" if entry in matched else "Unmatched"
            print(f"{status} | {entry.location} | {entry.day} | {entry.ref or '(blank)'} | "
                  f"{entry.direction} ${abs(entry.amount):,.2f} | {entry.description}")
            print("  " + " | ".join(notes))
    if len(matched) == len(bank) + len(ledger) and not any(duplicates.values()):
        print("No exceptions found." if matched else "No transactions found.")

    from cash_report import create_report
    path = FOLDER / "reconciliation_report.xlsx"
    create_report(path, bank, ledger, bank_bal, ledger_bal, matched,
                  candidates, duplicates, explain, locations, WINDOW)
    print(f"Saved {path}")


if __name__ == "__main__":
    try:
        main()
    except (OSError, BadZipFile, KeyError, ET.ParseError, ValueError) as error:
        raise SystemExit(f"Unable to reconcile: {error}") from error
