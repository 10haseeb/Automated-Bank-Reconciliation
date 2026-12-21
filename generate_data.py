"""Generate two fictional June 2026 cash records using only standard Python."""

from datetime import date
from pathlib import Path
from random import Random
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED


FOLDER = Path(__file__).resolve().parent
OPENING_CENTS = 1_000_000  # CAD 10,000.00


def transactions():
    """Each row contains day, reference, description and signed cents."""
    rng = Random(202606)
    customers = ["Cedar Cove Design", "Birch Lane Books", "Lakeview Studio"]
    suppliers = ["Spruce Office Supply", "Bayline Courier", "Elm Print Shop"]
    bank, ledger = [], []
    for number in range(1, 97):
        day = 1 + (number - 1) * 30 // 96
        if number % 2:
            ref = f"DEP-{3000 + number}"
            description = "Deposit - " + rng.choice(customers)
            cents = rng.randint(25_000, 180_000)
        else:
            ref = f"CHQ-{5000 + number // 2}"
            description = "Cheque - " + rng.choice(suppliers)
            cents = -rng.randint(10_000, 140_000)

        bank.append((day, ref, description, cents))
        # Two bookkeeping errors and two entries posted twice.
        error = {23: 4500, 68: -9000}.get(number, 0)
        entry = (day, ref, description, cents + error)
        ledger.append(entry)
        if number in (34, 77):
            ledger.append(entry)

    # Fees charged by the bank but missing from the books.
    bank.extend([
        (15, "FEE-0615", "Wire transfer fee", -1500),
        (30, "FEE-0630", "Monthly account fee", -2995),
    ])
    # Cheques and deposits that have not cleared by month-end.
    ledger.extend([
        (29, "CHQ-5049", "Cheque - Elm Print Shop", -62540),
        (30, "CHQ-5050", "Cheque - Bayline Courier", -31875),
        (30, "DEP-3097", "Deposit - Lakeview Studio", 127500),
        (30, "DEP-3098", "Deposit - Birch Lane Books", 84025),
    ])
    for rows in (bank, ledger):
        rows.sort(key=lambda row: row[0])
    return bank, ledger


# An Excel workbook is a ZIP archive of XML documents.
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml"


def money(cents, formula=""):
    # Save the calculated value too, for readers that do not run formulas.
    expression = f"<f>{formula}</f>" if formula else ""
    return f'<c s="2">{expression}<v>{cents / 100:.2f}</v></c>'


def label(value, style=0):
    return f'<c s="{style}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'


def worksheet(title, records):
    rows = []

    def add_row(*cells):
        rows.append(f'<row r="{len(rows) + 1}">{"".join(cells)}</row>')

    def excel_date(day):
        serial = (date(2026, 6, day) - date(1899, 12, 30)).days
        return f'<c s="1"><v>{serial}</v></c>'

    blank = "<c/>"
    balance = OPENING_CENTS
    add_row(label(f"{title} | June 2026 | CAD | Fictional data", 3))
    headers = ["Date", "Reference", "Description", "Receipts", "Payments", "Balance"]
    add_row(*(label(name, 3) for name in headers))
    add_row(excel_date(1), blank, label("Opening balance"), blank, blank, money(balance))
    for i, (day, ref, description, cents) in enumerate(records, start=4):
        balance += cents
        add_row(excel_date(day), label(ref), label(description),
                money(cents) if cents > 0 else blank,
                money(-cents) if cents < 0 else blank,
                money(balance, f"ROUND(F{i-1}+D{i}-E{i},2)"))

    last = len(rows)
    receipts = sum(max(row[3], 0) for row in records)
    payments = sum(max(-row[3], 0) for row in records)
    add_row(excel_date(30), blank, label("Totals and closing balance", 3),
            money(receipts, f"SUM(D4:D{last})"),
            money(payments, f"SUM(E4:E{last})"), money(balance, f"F{last}"))
    return f"""<worksheet xmlns="{MAIN}">
      <sheetViews><sheetView workbookViewId="0">
        <pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>
      </sheetView></sheetViews>
      <cols>
        <col min="1" max="2" width="16" customWidth="1"/>
        <col min="3" max="3" width="38" customWidth="1"/>
        <col min="4" max="6" width="19" customWidth="1"/>
      </cols>
      <sheetData>{''.join(rows)}</sheetData>
      <mergeCells count="1"><mergeCell ref="A1:F1"/></mergeCells>
    </worksheet>"""


def relationships(*links):
    items = "".join(
        f'<Relationship Id="rId{i}" Type="{REL}/{kind}" Target="{target}"/>'
        for i, (kind, target) in enumerate(links, 1)
    )
    return f'<Relationships xmlns="{PACKAGE}/relationships">{items}</Relationships>'


def write_workbook(path, title, records):
    # Exclusive creation protects existing files even after the initial check.
    with ZipFile(path, "x", ZIP_DEFLATED) as book:
        book.writestr("[Content_Types].xml", f"""<Types xmlns="{PACKAGE}/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="xml" ContentType="application/xml"/>
          <Override PartName="/xl/workbook.xml" ContentType="{MIME}.sheet.main+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="{MIME}.worksheet+xml"/>
          <Override PartName="/xl/styles.xml" ContentType="{MIME}.styles+xml"/>
        </Types>""")
        book.writestr("_rels/.rels", relationships(("officeDocument", "xl/workbook.xml")))
        book.writestr("xl/_rels/workbook.xml.rels", relationships(
            ("worksheet", "worksheets/sheet1.xml"), ("styles", "styles.xml")))
        book.writestr("xl/workbook.xml", f"""<workbook xmlns="{MAIN}" xmlns:r="{REL}">
          <sheets><sheet name="{title}" sheetId="1" r:id="rId1"/></sheets>
        </workbook>""")
        book.writestr("xl/styles.xml", f"""<styleSheet xmlns="{MAIN}">
          <numFmts count="2">
            <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
            <numFmt numFmtId="165" formatCode="&quot;$&quot;#,##0.00"/>
          </numFmts>
          <fonts count="2">
            <font><sz val="10"/><name val="Calibri"/></font>
            <font><b/><sz val="11"/><color rgb="FF145569"/><name val="Calibri"/></font>
          </fonts>
          <fills count="2"><fill><patternFill patternType="none"/></fill>
            <fill><patternFill patternType="gray125"/></fill></fills>
          <borders count="1"><border/></borders>
          <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
          <cellXfs count="4">
            <xf xfId="0" numFmtId="0" fontId="0" fillId="0" borderId="0"/>
            <xf xfId="0" numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
            <xf xfId="0" numFmtId="165" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
            <xf xfId="0" numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/>
          </cellXfs>
          <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
        </styleSheet>""")
        book.writestr("xl/worksheets/sheet1.xml", worksheet(title, records))


def main():
    bank_path = FOLDER / "bank_statement.xlsx"
    ledger_path = FOLDER / "general_ledger.xlsx"
    for path in (bank_path, ledger_path):
        if path.exists() or path.is_symlink():
            raise SystemExit(f"{path.name} already exists. No files were created.")

    bank, ledger = transactions()
    write_workbook(bank_path, "Bank Statement", bank)
    write_workbook(ledger_path, "General Ledger", ledger)
    print(f"Created {bank_path} and {ledger_path}")


if __name__ == "__main__":
    main()
