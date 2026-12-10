"""Gera um .xlsx só com a biblioteca padrão (zipfile + XML), sem openpyxl.

Uso: python -I tools/write_xlsx.py <entrada.json> <saida.xlsx>

Entrada:
{"sheets": [{"name": "Boletos", "columns": [{"title": "Vencimento", "type": "date", "width": 12}, ...], "rows": [[...], ...],
             "totals": {"Valor": "sum"}}]}
Tipos de coluna: text (padrão), number, money (R$ #.##0,00), date (ISO yyyy-mm-dd → data do Excel), int,
link (URL ou caminho, relativo à pasta da planilha, vira hiperlink clicável; valor "caminho|rótulo" mostra o rótulo).
Cabeçalho em negrito, linha congelada, filtro automático, larguras por coluna e linha de total opcional (SUM).
"""
import json
import sys
import zipfile
from datetime import date
from xml.sax.saxutils import escape

EPOCH = date(1899, 12, 30)


def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def clean(s):
    # remove caracteres de controle que o XML não aceita
    return "".join(ch for ch in str(s) if ch in "\t\n\r" or ord(ch) >= 32)


# estilos: 0 normal, 1 cabeçalho, 2 data, 3 dinheiro, 4 número, 5 inteiro, 6 total (negrito dinheiro), 7 hiperlink
STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="&quot;R$&quot; #,##0.00"/></numFmts>
<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="8">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""


def cell(ref, value, ctype):
    if value is None or value == "":
        return ""
    if ctype in ("number", "money", "int"):
        try:
            v = float(value)
            st = {"number": 4, "money": 3, "int": 5}[ctype]
            return f'<c r="{ref}" s="{st}"><v>{v!r}</v></c>'
        except (TypeError, ValueError):
            pass
    if ctype == "date":
        try:
            d = date.fromisoformat(str(value)[:10])
            return f'<c r="{ref}" s="2"><v>{(d - EPOCH).days}</v></c>'
        except ValueError:
            pass
    if ctype == "link":
        target, _, label = str(value).partition("|")
        target, label = clean(target).strip(), clean(label or target).strip()
        # HYPERLINK(): caminho relativo é resolvido a partir da pasta da planilha (o pacote pode ser movido/extraído)
        if target and len(target) <= 250 and len(label) <= 250:
            q = lambda x: escape(x.replace('"', '""'))
            return f'<c r="{ref}" t="str" s="7"><f>HYPERLINK("{q(target)}","{q(label)}")</f><v>{escape(label)}</v></c>'
        value = label or target
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(clean(value))}</t></is></c>'


def sheet_xml(sh):
    cols = [c if isinstance(c, dict) else {"title": c} for c in sh["columns"]]
    rows = sh.get("rows", [])
    n = len(cols)
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
           '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>',
           "<cols>"]
    for i, c in enumerate(cols):
        longest = max([len(str(r[i])) for r in rows[:200] if i < len(r) and r[i] is not None] or [0])
        w = c.get("width") or max(10, min(60, max(len(str(c["title"])), longest) + 2))
        out.append(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>')
    out.append("</cols><sheetData>")
    out.append('<row r="1">' + "".join(
        f'<c r="{col_letter(i)}1" t="inlineStr" s="1"><is><t>{escape(clean(c["title"]))}</t></is></c>' for i, c in enumerate(cols)) + "</row>")
    for r_i, row in enumerate(rows, start=2):
        out.append(f'<row r="{r_i}">' + "".join(
            cell(f"{col_letter(i)}{r_i}", row[i] if i < len(row) else None, cols[i].get("type", "text")) for i in range(n)) + "</row>")
    last = len(rows) + 1
    totals = sh.get("totals") or {}
    if totals and rows:
        t_r = last + 1
        cells = []
        for i, c in enumerate(cols):
            if totals.get(c["title"]) == "sum":
                # valor já calculado junto da fórmula: leitores sem motor de cálculo (pandas, MarkItDown) veem o total
                total = 0.0
                for r in rows:
                    try:
                        total += float(r[i]) if i < len(r) and r[i] not in (None, "") else 0.0
                    except (TypeError, ValueError):
                        pass
                cells.append(f'<c r="{col_letter(i)}{t_r}" s="6"><f>SUM({col_letter(i)}2:{col_letter(i)}{last})</f><v>{round(total, 2)!r}</v></c>')
            elif i == 0:
                cells.append(f'<c r="A{t_r}" t="inlineStr" s="1"><is><t>Total</t></is></c>')
        out.append(f'<row r="{t_r}">' + "".join(cells) + "</row>")
    out.append("</sheetData>")
    if rows:
        out.append(f'<autoFilter ref="A1:{col_letter(n - 1)}{last}"/>')
    out.append("</worksheet>")
    return "".join(out)


def main():
    spec = json.load(open(sys.argv[1], encoding="utf-8"))
    sheets = spec["sheets"]
    names = []
    for s in sheets:
        nm = "".join(ch for ch in str(s["name"]) if ch not in '[]:*?/\\')[:31] or "Planilha"
        while nm in names:
            nm = nm[:28] + f"_{len(names)}"
        names.append(nm)
    with zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                             for i in range(len(sheets))) + "</Types>")
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                   "</Relationships>")
        z.writestr("xl/workbook.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + "".join(f'<sheet name="{escape(nm)}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, nm in enumerate(names))
                   + "</sheets></workbook>")
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>'
                             for i in range(len(sheets)))
                   + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                   "</Relationships>")
        z.writestr("xl/styles.xml", STYLES)
        for i, s in enumerate(sheets):
            z.writestr(f"xl/worksheets/sheet{i + 1}.xml", sheet_xml(s))
    print(sys.argv[2])


if __name__ == "__main__":
    main()
