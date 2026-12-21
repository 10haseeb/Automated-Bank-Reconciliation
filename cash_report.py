"""Excel report for reconcile.py. Uses the standard library only."""
from datetime import date
from decimal import Decimal
from io import BytesIO
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006"
DRAW = "http://schemas.openxmlformats.org/drawingml/2006/"
NAMES = ["Executive Dashboard", "Bank Reconciliation", "Matched Transactions",
         "Exceptions", "Proposed Journal Entries", "Control Checks"]
TEXT, TITLE, SUB, HEAD, MONEY, RATE, DAY, NUM, FLAG, TOTAL = range(10)


def styles():
    fonts = "".join(f'<font><b val="{bold}"/><sz val="{size}"/><color rgb="FF{color}"/>'
                    f'<name val="Calibri"/></font>' for bold, size, color in [
                        (0, 10, "20394C"), (1, 16, "FFFFFF"), (1, 10, "FFFFFF"),
                        (1, 10, "875000"), (1, 10, "104C54")])
    fills = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    for color in ("16344C", "106961", "EDF5F8", "FFF1CF", "D9F1EC"):
        fills += f'<fill><patternFill patternType="solid"><fgColor rgb="FF{color}"/><bgColor indexed="64"/></patternFill></fill>'
    formats = ""
    for i, (font, fill, fmt) in enumerate([
            (0,0,0),(1,2,0),(0,4,0),(2,3,0),(0,0,164),(0,0,10),
            (0,0,165),(0,0,3),(3,5,0),(4,6,164)]):
        align = "right" if fmt else "left"
        formats += (f'<xf xfId="0" fontId="{font}" fillId="{fill}" borderId="0" numFmtId="{fmt}" '
                    'applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1">'
                    f'<alignment horizontal="{align}" vertical="center" wrapText="1"/></xf>')
    return f"""<styleSheet xmlns="{MAIN}"><numFmts count="2">
    <numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.00;[Red](&quot;$&quot;#,##0.00);&quot;–&quot;"/>
    <numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts>
    <fonts count="5">{fonts}</fonts><fills count="7">{fills}</fills>
    <borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="10">{formats}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
    <dxfs count="1"><dxf><font><color rgb="FFAA3030"/></font><fill><patternFill><bgColor rgb="FFFFE6DF"/></patternFill></fill></dxf></dxfs>
    </styleSheet>"""


def formula(expression, cached, style=MONEY):
    return cached, style, expression


def cell(address, item):
    if item is None:
        return ""
    expr = ""
    if isinstance(item, tuple):
        value, style, *rest = item
        if rest:
            expr = f"<f>{escape(rest[0])}</f>"
    elif isinstance(item, date):
        value, style = (item - date(1899, 12, 30)).days, DAY
    else:
        value = item
        style = MONEY if isinstance(item, Decimal) else NUM if isinstance(item, int) else TEXT
    attr = f'r="{address}" s="{style}"'
    if isinstance(value, str):
        safe = escape(value)
        if expr:
            return f'<c {attr} t="str">{expr}<v>{safe}</v></c>'
        return f'<c {attr} t="inlineStr"><is><t>{safe}</t></is></c>'
    return f'<c {attr}>{expr}<v>{value}</v></c>'


class Sheet:
    def __init__(self, index, widths, note, headers):
        self.index, self.widths, self.rows = index, widths, []
        self.add((NAMES[index], TITLE), height=34)
        self.add((note, SUB), height=34)
        self.add(*[(h, HEAD) for h in headers], height=30)

    def add(self, *values, height=24):
        n = len(self.rows) + 1
        cells = "".join(cell(f"{chr(65+j)}{n}", v) for j, v in enumerate(values))
        self.rows.append(f'<row r="{n}" ht="{height}" customHeight="1">{cells}</row>')

    def xml(self):
        end = chr(64 + len(self.widths))
        last = len(self.rows)
        cols = "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
                       for i, w in enumerate(self.widths, 1))
        filt = f'<autoFilter ref="A3:{end}{last}"/>' if self.index in (2,3,4) and last > 3 else ""
        warn = ""
        if self.index in (2,5) and last > 3:
            col = "K" if self.index == 2 else "D"
            warn = (f'<conditionalFormatting sqref="{col}4:{col}{last}">'
                    '<cfRule type="cellIs" dxfId="0" priority="1" operator="equal">'
                    '<formula>"REVIEW"</formula></cfRule></conditionalFormatting>')
        drawing = '<drawing r:id="rId1"/>' if self.index == 0 else ""
        return f"""<worksheet xmlns="{MAIN}" xmlns:r="{REL}">
        <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
        <sheetViews><sheetView workbookViewId="0" showGridLines="0">
        <pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>
        </sheetView></sheetViews><cols>{cols}</cols><sheetData>{''.join(self.rows)}</sheetData>{filt}
        <mergeCells count="2"><mergeCell ref="A1:{end}1"/><mergeCell ref="A2:{end}2"/></mergeCells>{warn}
        <pageMargins left="0.3" right="0.3" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>
        <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>{drawing}</worksheet>"""


def relationships(*items):
    links = "".join(f'<Relationship Id="rId{i}" Type="{REL}/{kind}" Target="{target}"/>'
                    for i, (kind, target) in enumerate(items, 1))
    return f'<Relationships xmlns="{PKG}/relationships">{links}</Relationships>'


def charts(book, totals, counts):
    # Native Excel charts use the dashboard cells and include initial cached values.
    anchors = ""
    for i, (title, columns) in enumerate([("Transactions by source", "BC"),
                                          ("Unmatched rows by source", "D")], 1):
        start = (i-1)*3
        anchors += f"""<xdr:twoCellAnchor><xdr:from><xdr:col>{start}</xdr:col><xdr:colOff>0</xdr:colOff>
        <xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{start+3}</xdr:col>
        <xdr:colOff>0</xdr:colOff><xdr:row>25</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
        <xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{i+1}" name="{title}"/>
        <xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
        <a:graphic><a:graphicData uri="{DRAW}chart"><c:chart r:id="rId{i}"/></a:graphicData></a:graphic>
        </xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"""
        series = ""
        for j, col in enumerate(columns):
            name, color, nums = {"B": ("Total","274865",totals), "C": ("Matched","158574",counts),
                                 "D": ("Unmatched","D28B30",[t-m for t,m in zip(totals,counts)])}[col]
            series += f"""<c:ser><c:idx val="{j}"/><c:order val="{j}"/><c:tx><c:v>{name}</c:v></c:tx>
            <c:spPr><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></c:spPr>
            <c:cat><c:strRef><c:f>'Executive Dashboard'!$A$4:$A$5</c:f><c:strCache><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>Bank</c:v></c:pt><c:pt idx="1"><c:v>Ledger</c:v></c:pt></c:strCache></c:strRef></c:cat>
            <c:val><c:numRef><c:f>'Executive Dashboard'!${col}$4:${col}$5</c:f><c:numCache>
            <c:formatCode>0</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>{nums[0]}</c:v></c:pt>
            <c:pt idx="1"><c:v>{nums[1]}</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>"""
        book.writestr(f"xl/charts/chart{i}.xml", f"""<c:chartSpace xmlns:c="{DRAW}chart" xmlns:a="{DRAW}main">
        <c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1300"/>
        <a:t>{title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/>
        <c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>{series}
        <c:dLbls><c:showVal val="1"/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:barChart>
        <c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
        <c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:axPos val="l"/>
        <c:majorGridlines/><c:crossAx val="1"/><c:crossBetween val="between"/></c:valAx></c:plotArea>
        <c:legend><c:legendPos val="b"/></c:legend><c:plotVisOnly val="0"/></c:chart></c:chartSpace>""")
    book.writestr("xl/drawings/drawing1.xml", f'<xdr:wsDr xmlns:xdr="{DRAW}spreadsheetDrawing" xmlns:a="{DRAW}main" xmlns:c="{DRAW}chart" xmlns:r="{REL}">{anchors}</xdr:wsDr>')
    book.writestr("xl/worksheets/_rels/sheet1.xml.rels", relationships(("drawing","../drawings/drawing1.xml")))
    book.writestr("xl/drawings/_rels/drawing1.xml.rels", relationships(*[("chart", f"../charts/chart{i}.xml") for i in (1,2)]))


def save(path, sheets, totals, counts):
    buffer = BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED) as book:
        prefix = "application/vnd.openxmlformats-officedocument."
        types = {"workbook.xml":"spreadsheetml.sheet.main", "styles.xml":"spreadsheetml.styles",
                 "drawings/drawing1.xml":"drawing", "charts/chart1.xml":"drawingml.chart",
                 "charts/chart2.xml":"drawingml.chart"}
        tabs, links = "", []
        for n, sheet in enumerate(sheets, 1):
            part = f"worksheets/sheet{n}.xml"
            types[part] = "spreadsheetml.worksheet"
            book.writestr("xl/" + part, sheet.xml())
            tabs += f'<sheet name="{NAMES[n-1]}" sheetId="{n}" r:id="rId{n}"/>'
            links.append(("worksheet", part))
        overrides = "".join(f'<Override PartName="/xl/{key}" ContentType="{prefix}{value}+xml"/>'
                            for key,value in types.items())
        book.writestr("[Content_Types].xml", f"""<Types xmlns="{PKG}/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>""")
        book.writestr("_rels/.rels", relationships(("officeDocument","xl/workbook.xml")))
        book.writestr("xl/workbook.xml", f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>{tabs}</sheets><calcPr calcMode="auto" fullCalcOnLoad="1"/></workbook>')
        book.writestr("xl/_rels/workbook.xml.rels", relationships(*links, ("styles","styles.xml")))
        book.writestr("xl/styles.xml", styles())
        charts(book, totals, counts)
    # Check every XML part before creating the final file.
    from xml.etree import ElementTree
    with ZipFile(buffer) as archive:
        for part in archive.namelist():
            ElementTree.fromstring(archive.read(part))
    with path.open("xb") as output:
        output.write(buffer.getvalue())


def create_report(path, bank, ledger, bank_bal, ledger_bal, matched,
                  candidates, duplicates, explain, locations, window):
    if path.exists():
        raise FileExistsError(f"{path.name} already exists. Rename the previous report before rerunning.")
    pairs = [(b, candidates[b][0]) for b in bank if b in matched]
    data = bank + ledger
    totals = [len(bank), len(ledger)]
    counts = [len(pairs)] * 2
    dates = [x.day for x in data]
    period = f"{min(dates)} to {max(dates)}" if dates else "No activity"
    dash = Sheet(0, [24,19,19,21,20,23],
                 f"CAD   |   Transaction dates  {period}   |   Each matched pair represents two source rows.",
                 ["Source","Total rows","Matched","Unmatched","Match rate","Review flags"])
    rec = Sheet(1, [40,21,74], "CAD   |   Bank less ledger. Timing items and journal entries are estimates pending review.",
                ["Reconciliation item","Amount (CAD)","Basis"])
    matches = Sheet(2, [12,15,18,32,18,12,15,18,32,18,15],
                    f"CAD   |   Receipts are positive and payments are negative. Each pair must be unique within {window} calendar days.",
                    ["Bank row","Bank date","Bank ref","Bank description","Bank CAD","Ledger row","Ledger date","Ledger ref","Ledger description","Ledger CAD","Pair check"])
    exc = Sheet(3, [13,10,15,18,32,18,16,24,48,42],
                "CAD   |   Review flags may include matched rows. A repeated transaction is not proof of an error.",
                ["Source","Row","Date","Reference","Description","Signed CAD","Status","Category","Explanation","Recommended action"])
    je = Sheet(4, [17,15,20,28,18,22,18,20,45],
               "CAD   |   Draft entries only. Verify the charge and obtain approval before posting. No entries have been posted.",
               ["Bank row","Date","Reference","Debit account","Debit CAD","Credit account","Credit CAD","Status","Evidence required"])
    checks = Sheet(5, [41,20,20,16,60],
                   "CAD   |   PASS indicates agreement for that test only. Investigate every REVIEW before signing off.",
                   ["Control","Actual","Expected","Result","What to verify"])
    for i,(b,l) in enumerate(pairs,4):
        test = (f'AND(C{i}<>"",C{i}=H{i},E{i}=J{i},E{i}<>0,ABS(B{i}-G{i})<={window},'
                f'COUNTIF(A$4:A${len(pairs)+3},A{i})=1,COUNTIF(F$4:F${len(pairs)+3},F{i})=1)')
        matches.add(b.row,b.day,b.ref,b.description,b.amount,l.row,l.day,l.ref,l.description,l.amount,
                    formula(f'IF({test},"PASS","REVIEW")',"PASS",TEXT),height=40)

    timing = {"Deposit in transit":Decimal(0), "Outstanding cheque":Decimal(0)}
    fees = Decimal(0)
    flags = [0,0]
    exception_end = 3 + sum(x not in matched or bool(duplicates[x]) for x in data)
    for x in data:
        if x in matched and not duplicates[x]:
            continue
        is_bank = x.source == "Bank"
        flags[0 if is_bank else 1] += 1
        other = ledger if is_bank else bank
        reason = "" if x in matched else explain(x, other, matched, candidates, duplicates)
        category, action = "Manual review", "Check the source document, date, direction and reference."
        if duplicates[x]:
            category = "Potential duplicate"
            reason = (reason + " Repeats " + locations(duplicates[x])).strip()
            action = "Verify each posting against independent evidence before considering reversal."
        elif reason.startswith("Ambiguous"):
            category = "Ambiguous"
            action = "Compare all candidates and confirm which entry cleared."
        elif reason.startswith("Possible amount"):
            category = "Amount discrepancy"
            action = "Compare the invoice and bank advice. Confirm the correct amount and account."
        elif reason in ("Possible deposit in transit","Possible outstanding cheque"):
            category = reason[9:].capitalize()
            timing[category] += x.amount
            action = "Trace to the next bank statement and verify the cut-off date."
        elif reason == "Possible unrecorded bank fee":
            category = "Possible bank fee"
            action = "Check the fee notice and ledger before approving the proposed entry."
            fees -= x.amount
            j = len(je.rows)+1
            # Link by bank row so sorting the exceptions cannot change a draft amount.
            fee_lookup = (f'-SUMIFS(Exceptions!$F$4:$F${exception_end},'
                          f'Exceptions!$A$4:$A${exception_end},"Bank",'
                          f'Exceptions!$B$4:$B${exception_end},A{j},'
                          f'Exceptions!$H$4:$H${exception_end},"Possible bank fee")')
            je.add(x.row,x.day,x.ref,"Bank charges expense",formula(fee_lookup,-x.amount),
                   "Cash at bank",formula(f"E{j}",-x.amount),("Pending approval",FLAG),
                   "Confirm the fee notice and check for an existing posting.",height=42)
        exc.add(x.source,x.row,x.day,x.ref,x.description,x.amount,
                "Matched" if x in matched else "Unmatched",(category,FLAG),reason,action,height=70)

    def span(sheet, col):
        return f"'{NAMES[sheet.index]}'!${col}$4:${col}${max(4,len(sheet.rows))}"

    for i, source in enumerate(("Bank","Ledger","Combined"),4):
        n = i-4
        total = totals[n] if n<2 else sum(totals)
        count = counts[n] if n<2 else sum(counts)
        flagged = flags[n] if n<2 else sum(flags)
        dash.add(source, total if n<2 else formula("SUM(B4:B5)",total,NUM),
                 formula(f"COUNT({span(matches,'A' if n==0 else 'F')})" if n<2 else "SUM(C4:C5)",count,NUM),
                 formula(f"B{i}-C{i}",total-count,NUM),
                 formula(f'IF(B{i}=0,"N/A",C{i}/B{i})',count/total if total else "N/A",RATE),
                 formula(f'COUNTIF({span(exc,"A")},A{i})' if n<2 else "SUM(F4:F5)",flagged,NUM))
    bclose, lclose = bank_bal["closing"], ledger_bal["closing"]
    raw = bclose-lclose
    adjusted = bclose + sum(timing.values())
    remaining = adjusted - lclose + fees
    rec.add("Bank closing balance",bclose,"Reported closing balance in bank_statement.xlsx")
    rec.add("Ledger closing balance",lclose,"Reported closing balance in general_ledger.xlsx")
    rec.add("Original difference",formula("B4-B5",raw,TOTAL),"Before any proposed changes.")
    for name, value in timing.items():
        rec.add(name,formula(f'SUMIF({span(exc,"H")},"{name}",{span(exc,"F")})',value),
                "Potential timing difference only. Confirm subsequent clearance.")
    rec.add("Bank after potential timing items",formula("SUM(B4,B7:B8)",adjusted,TOTAL),"Includes only identified ledger timing items.")
    rec.add("Difference before proposed entries",formula("B9-B5",adjusted-lclose,TOTAL),"No proposed journal entry is included in this figure.")
    rec.add("Proposed cash adjustment",formula(f'-SUM({span(je,"G")})',-fees),"Possible fees reduce cash if approved. No posting has occurred.")
    rec.add("Ledger if proposals are approved",formula("B5+B11",lclose-fees,TOTAL),"Illustrative adjusted balance.")
    rec.add("Remaining unreconciled difference",formula("B9-B12",remaining,TOTAL),"Illustrative only. Disputed amounts and duplicate flags remain open.")
    rec.add("Bank opening balance",bank_bal["opening"],"Source balance used to check bank activity.")
    rec.add("Ledger opening balance",ledger_bal["opening"],"Source balance used to check ledger activity.")
    dash.add(("Original gap",SUB),formula("'Bank Reconciliation'!B6",raw,TOTAL),
             ("After timing",SUB),formula("'Bank Reconciliation'!B10",adjusted-lclose,TOTAL),
             ("If approved",SUB),formula("'Bank Reconciliation'!B13",remaining,TOTAL))
    dash.add("Matched pairs",formula("C4",len(pairs),NUM),"Draft entries",formula(f'COUNT({span(je,"A")})',len(je.rows)-3,NUM),
             "Open rows",formula("D6",sum(totals)-sum(counts),NUM))
    dash.add(("Review all flags",FLAG),"See Exceptions","", "Amounts in CAD","", "No entries posted")

    def control(label, actual, expected, note, currency=False):
        row = len(checks.rows)+1
        style = MONEY if currency else NUM
        def metric(value):
            return formula(*value,style) if isinstance(value,tuple) else (value,style)
        a, b = metric(actual), metric(expected)
        status = "PASS" if a[0] == b[0] else "REVIEW"
        checks.add(label,a,b,formula(f'IF(ROUND(B{row}-C{row},2)=0,"PASS","REVIEW")',status,TEXT),
                   note,height=40)

    rec_ref = "'Bank Reconciliation'!"
    for idx,(name,entries,balances,col) in enumerate([
            ("Bank",bank,bank_bal,"E"),("Ledger",ledger,ledger_bal,"J")]):
        missing = [x for x in entries if x not in matched]
        criteria = f'{span(exc,"A")},"{name}",{span(exc,"G")},"Unmatched"'
        control(name+" transaction coverage",
                (f"COUNT({span(matches,col)})+COUNTIFS({criteria})",len(pairs)+len(missing)),
                (f"'Executive Dashboard'!B{4+idx}",len(entries)),
                "Each source row must appear in a pair or as unmatched. Matched flags do not count twice.")
        activity = sum((x.amount for x in entries),Decimal(0))
        movement = f'SUM({span(matches,col)})+SUMIFS({span(exc,"F")},{criteria})'
        control(name+" net activity",(movement,activity),activity,
                "Compare signed movements in the report with the original transaction total.",True)
        control(name+" closing cash",(f"{rec_ref}B{14+idx}+{movement}",balances["opening"]+activity),
                (f"{rec_ref}B{4+idx}",balances["closing"]),
                "Opening cash plus receipts less payments must equal closing cash.",True)
    control("Opening balance agreement",(rec_ref+"B14",bank_bal["opening"]),
            (rec_ref+"B15",ledger_bal["opening"]),"Investigate any prior-period difference.",True)
    control("Pairs passing all tests",(f'COUNTIF({span(matches,"K")},"PASS")',len(pairs)),
            (f"COUNT({span(matches,'A')})",len(pairs)),
            "Verify reference, signed amount, date window and unique source rows.")
    control("Matched cash difference",(f"SUM({span(matches,'E')})-SUM({span(matches,'J')})",
            sum((b.amount-l.amount for b,l in pairs),Decimal(0))),0,
            "Both sides of matched activity should have the same net value.",True)
    control("Journal debits versus credits",(f"SUM({span(je,'E')})",fees),
            (f"SUM({span(je,'G')})",fees),"Draft entries must balance before approval.",True)
    control("Reconciliation arithmetic",(rec_ref+"B13",remaining),
            (f"{rec_ref}B6+{rec_ref}B7+{rec_ref}B8-{rec_ref}B11",raw+sum(timing.values())+fees),
            "Rebuild the projected difference from the original gap and signed adjustments.",True)
    control("Remaining difference",(rec_ref+"B13",remaining),0,
            "A nonzero balance requires investigation. Never post a balancing amount.",True)
    control("Rows requiring investigation",(f"COUNTA({span(exc,'A')})",sum(flags)),0,
            "Review every flagged row even if the net difference is zero.")
    save(path,[dash,rec,matches,exc,je,checks],totals,counts)
