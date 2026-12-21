"""Writes test/fixtures/Portfolio.xlsx: a real (minimal) xlsx mirroring the
fake core's canned workbook, with cached values, using only the stdlib.
Usage: python3 test/scripts/make-portfolio-xlsx.py
"""
import math
import os
import zipfile
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, '..', 'fixtures', 'Portfolio.xlsx')

TICKERS = [('AAPL', 1200, 231.4, 0.182), ('MSFT', 800, 428.15, 0.141), ('NVDA', 1500, 138.2, 0.553), ('JPM', 950, 241.9, 0.214),
           ('XOM', 1100, 117.35, 0.036), ('UNH', 300, 512.6, -0.067), ('LVMH', 400, 642.1, -0.094), ('TSM', 700, 188.75, 0.312)]
MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
PORT = [0.021, -0.012, 0.034, 0.018, -0.026, 0.041, 0.012, -0.008, 0.027, 0.015, 0.031, 0.009]
BENCH = [0.016, -0.009, 0.028, 0.011, -0.031, 0.035, 0.01, -0.004, 0.021, 0.012, 0.024, 0.007]

# sheet -> list of (ref, value or None, formula or None, style id)
# styles: 0 general, 1 #,##0, 2 #,##0.00, 3 0.0%, 4 0.00%, 5 $#,##0, 6 0.0000, 7 0.00, 8 €#,##0
sheets = {}

inputs = [('A1', 'Assumption', None, 0), ('B1', 'Value', None, 0), ('A2', 'FX USD/EUR', None, 0), ('B2', 1.08, None, 6),
          ('A3', 'Risk-free rate', None, 0), ('B3', 0.04, None, 4), ('A4', 'Management fee', None, 0), ('B4', 0.0075, None, 4),
          ('A5', 'Benchmark return', None, 0), ('B5', 0.062, None, 4)]
sheets['Inputs'] = inputs

h = [(f'{c}1', t, None, 0) for c, t in zip('ABCDEF', ['Ticker', 'Shares', 'Price', 'Market Value', 'Weight', 'Return'])]
mv = [s * p for _, s, p, _ in TICKERS]
total = sum(mv)
for i, (t, s, p, r) in enumerate(TICKERS):
    row = i + 2
    h += [(f'A{row}', t, None, 0), (f'B{row}', s, None, 1), (f'C{row}', p, None, 2), (f'D{row}', s * p, f'B{row}*C{row}', 1),
          (f'E{row}', s * p / total, f'D{row}/$D$10', 3), (f'F{row}', r, None, 3)]
port_ret = sum(m / total * t[3] for m, t in zip(mv, TICKERS))
h += [('A10', 'Total', None, 0), ('B10', sum(t[1] for t in TICKERS), 'SUM(B2:B9)', 1), ('D10', total, 'SUM(D2:D9)', 1),
      ('E10', 1.0, 'SUM(E2:E9)', 3), ('F10', port_ret, 'SUMPRODUCT(E2:E9,F2:F9)', 3)]
sheets['Holdings'] = h

m = [(f'{c}1', t, None, 0) for c, t in zip('ABCDE', ['Month', 'Portfolio', 'Benchmark', 'Cumulative', 'Active'])]
cum = 0.0
for i, mon in enumerate(MONTHS):
    row = i + 2
    cum = PORT[i] if i == 0 else (1 + cum) * (1 + PORT[i]) - 1
    m += [(f'A{row}', f'{mon} 25', None, 0), (f'B{row}', PORT[i], None, 3), (f'C{row}', BENCH[i], None, 3),
          (f'D{row}', cum, f'B{row}' if i == 0 else f'(1+D{row - 1})*(1+B{row})-1', 3), (f'E{row}', PORT[i] - BENCH[i], f'B{row}-C{row}', 3)]
sheets['Monthly'] = m

mean = sum(PORT) / 12
sd = math.sqrt(sum((x - mean) ** 2 for x in PORT) / 11)
s = [('A1', 'Portfolio summary', None, 0)]
rows = [('Total NAV (USD)', total, 'Holdings!D10', 5), ('Total NAV (EUR)', total / 1.08, 'B2/Inputs!B2', 8),
        ('Portfolio return', port_ret, 'Holdings!F10', 4), ('Excess vs benchmark', port_ret - 0.062, 'B4-Inputs!B5', 4),
        ('Net return after fees', port_ret - 0.0075, 'B4-Inputs!B4', 4), ('Holdings count', 8, 'COUNT(Holdings!B2:B9)', 0),
        ('Largest position', max(mv), 'MAX(Holdings!D2:D9)', 5),
        ('Sharpe (approx.)', round((port_ret - 0.04) / (sd * math.sqrt(12)), 2), 'ROUND((B4-Inputs!B3)/(STDEV(Monthly!B2:B13)*SQRT(12)),2)', 7)]
for i, (label, v, f, st) in enumerate(rows):
    s += [(f'A{i + 2}', label, None, 0), (f'B{i + 2}', v, f, st)]
sheets['Summary'] = s

shared = []


def sst(text):
    if text not in shared:
        shared.append(text)
    return shared.index(text)


def sheet_xml(cells):
    by_row = {}
    for ref, v, f, st in cells:
        r = int(''.join(ch for ch in ref if ch.isdigit()))
        by_row.setdefault(r, []).append((ref, v, f, st))
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData>']
    for r in sorted(by_row):
        out.append(f'<row r="{r}">')
        for ref, v, f, st in sorted(by_row[r], key=lambda c: (len(c[0]), c[0])):
            fx = f'<f>{escape(f)}</f>' if f else ''
            if isinstance(v, str):
                out.append(f'<c r="{ref}" s="{st}" t="s">{fx}<v>{sst(v)}</v></c>')
            else:
                out.append(f'<c r="{ref}" s="{st}">{fx}<v>{repr(float(v)) if isinstance(v, float) else v}</v></c>')
        out.append('</row>')
    out.append('</sheetData></worksheet>')
    return ''.join(out)


names = list(sheets)
files = {
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + ''.join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(len(names)))
    + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>'
    + ''.join(f'<sheet name="{n}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, n in enumerate(names))
    + '</sheets><definedNames><definedName name="FxRate">Inputs!$B$2</definedName><definedName name="HoldingsTable">Holdings!$A$1:$F$9</definedName>'
    '<definedName name="MonthlyReturns">Monthly!$A$1:$C$13</definedName><definedName name="TotalNAV">Summary!$B$2</definedName></definedNames></workbook>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>' for i in range(len(names)))
    + f'<Relationship Id="rId{len(names) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    f'<Relationship Id="rId{len(names) + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>',
    'xl/styles.xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<numFmts count="4"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/><numFmt numFmtId="165" formatCode="0.0000"/><numFmt numFmtId="166" formatCode="0.0%"/><numFmt numFmtId="167" formatCode="&quot;€&quot;#,##0"/></numFmts>'
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="9"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0"/></styleSheet>',
}
for i, n in enumerate(names):
    files[f'xl/worksheets/sheet{i + 1}.xml'] = sheet_xml(sheets[n])
files['xl/sharedStrings.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                                 f'count="{len(shared)}" uniqueCount="{len(shared)}">' + ''.join(f'<si><t>{escape(t)}</t></si>' for t in shared) + '</sst>')
os.makedirs(os.path.dirname(OUT), exist_ok=True)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for name in ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml'] + [f'xl/worksheets/sheet{i + 1}.xml' for i in range(len(names))] + ['xl/sharedStrings.xml']:
        z.writestr(name, files[name])
print('wrote', os.path.normpath(OUT))
