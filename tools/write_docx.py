"""Gera um .docx só com a biblioteca padrão (zipfile + XML), sem python-docx.

Uso: python -I tools/write_docx.py <entrada.json> <saida.docx>

Entrada:
{"title": "...", "subtitle": "...", "footer": "texto do rodapé (+ nº da página)",
 "blocks": [
   {"type": "h1", "text": "...", "page_break": true},
   {"type": "h2", "text": "..."},
   {"type": "p", "runs": [...], "note": true},              # note = texto menor, cinza e itálico
   {"type": "bullets", "items": [runs, ...]},
   {"type": "numbered", "items": [runs, ...]},
   {"type": "kv", "items": [["Rótulo", runs], ...]},        # "Rótulo: valor" em linhas compactas
   {"type": "table", "columns": [{"title": "...", "width": 1500, "align": "right"}], "rows": [[cell, ...]],
    "row_fills": ["FDECEA", null, ...]}
 ]}
runs: texto simples, ou lista de {"text", "bold", "italic", "color", "size" (meio-pontos), "link" (URL ou caminho relativo)}.
Larguras de tabela em twips (A4 com margens de 2 cm = 9638 de largura útil). Links relativos funcionam a partir da pasta do .docx.
"""
import json
import sys
import zipfile
from xml.sax.saxutils import escape

W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
BLUE, LIGHT, GREY = "1F4E79", "2E75B6", "595959"
PAGE_W = 9638


def clean(s):
    return "".join(ch for ch in str(s) if ch in "\t\n" or ord(ch) >= 32)


class Doc:
    def __init__(self):
        self.links = []

    def link_id(self, target):
        self.links.append(target)
        return f"rIdL{len(self.links)}"

    def runs(self, runs, size=None, color=None, italic=False):
        if runs is None:
            return ""
        if isinstance(runs, (str, int, float)):
            runs = [{"text": str(runs)}]
        out = []
        for r in runs:
            if isinstance(r, str):
                r = {"text": r}
            # ordem exigida pelo schema: rStyle, b, i, color, sz, u
            link = bool(r.get("link"))
            c = r.get("color") or color or ("0563C1" if link else None)
            sz = r.get("size") or size
            props = [p for p in (
                '<w:rStyle w:val="Hyperlink"/>' if link else "",
                "<w:b/>" if r.get("bold") else "",
                "<w:i/>" if (r.get("italic") or italic) else "",
                f'<w:color w:val="{c}"/>' if c else "",
                f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>' if sz else "",
                '<w:u w:val="single"/>' if link else "") if p]
            parts = clean(r.get("text", "")).split("\n")
            body = '<w:br/>'.join(f'<w:t xml:space="preserve">{escape(t)}</w:t>' for t in parts)
            run = f'<w:r><w:rPr>{"".join(props)}</w:rPr>{body}</w:r>'
            if r.get("link"):
                target = str(r["link"]).replace("\\", "/")
                run = f'<w:hyperlink r:id="{self.link_id(target)}" w:history="1">{run}</w:hyperlink>'
            out.append(run)
        return "".join(out)

    def para(self, inner, style=None, num=None, after=None, before=None, align=None, keep=False, page_break=False):
        ppr = []
        if style:
            ppr.append(f'<w:pStyle w:val="{style}"/>')
        if keep:
            ppr.append("<w:keepNext/>")
        if page_break:
            ppr.append("<w:pageBreakBefore/>")
        if num:
            ppr.append(f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num}"/></w:numPr>')
        if after is not None or before is not None:
            ppr.append(f'<w:spacing w:before="{before or 0}" w:after="{after if after is not None else 80}"/>')
        if align:
            ppr.append(f'<w:jc w:val="{align}"/>')
        return f'<w:p><w:pPr>{"".join(ppr)}</w:pPr>{inner}</w:p>'

    def table(self, b):
        cols = b["columns"]
        widths = [int(c.get("width") or PAGE_W // len(cols)) for c in cols]
        total = sum(widths)
        border = '<w:top w:val="single" w:sz="4" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:color="BFBFBF"/>' \
                 '<w:bottom w:val="single" w:sz="4" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:color="BFBFBF"/>' \
                 '<w:insideH w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideV w:val="single" w:sz="4" w:color="BFBFBF"/>'
        out = [f'<w:tbl><w:tblPr><w:tblW w:w="{total}" w:type="dxa"/><w:tblBorders>{border}</w:tblBorders><w:tblLayout w:type="fixed"/>'
               '<w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar>'
               '</w:tblPr><w:tblGrid>' + "".join(f'<w:gridCol w:w="{w}"/>' for w in widths) + "</w:tblGrid>"]

        def tc(content, w, fill=None, align=None, header=False):
            shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ""
            runs = [{"text": str(content), "bold": True, "color": "FFFFFF"}] if header else content
            return (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{shd}</w:tcPr>'
                    + self.para(self.runs(runs, size=18), after=0, align=align) + "</w:tc>")

        out.append('<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>'
                   + "".join(tc(c["title"], widths[i], BLUE, header=True) for i, c in enumerate(cols)) + "</w:tr>")
        fills = b.get("row_fills") or []
        for ri, row in enumerate(b.get("rows", [])):
            fill = (fills[ri] if ri < len(fills) else None) or ("F2F6FA" if ri % 2 else None)
            out.append('<w:tr><w:trPr><w:cantSplit/></w:trPr>' + "".join(
                tc(row[i] if i < len(row) and row[i] is not None else "", widths[i], fill, cols[i].get("align"))
                for i in range(len(cols))) + "</w:tr>")
        out.append("</w:tbl>")
        return "".join(out) + self.para("", after=60)

    def body(self, spec):
        out = []
        if spec.get("title"):
            out.append(self.para(self.runs(spec["title"]), style="Title"))
        if spec.get("subtitle"):
            out.append(self.para(self.runs(spec["subtitle"], color=GREY), after=120))
        for b in spec.get("blocks", []):
            t = b.get("type")
            if t in ("h1", "h2"):
                out.append(self.para(self.runs(b.get("text", "")), style="Heading1" if t == "h1" else "Heading2", page_break=b.get("page_break")))
            elif t == "p":
                if b.get("note"):
                    out.append(self.para(self.runs(b.get("runs"), size=18, color=GREY, italic=True)))
                else:
                    out.append(self.para(self.runs(b.get("runs"))))
            elif t in ("bullets", "numbered"):
                for it in b.get("items", []):
                    out.append(self.para(self.runs(it), num=1 if t == "bullets" else 2, after=60))
            elif t == "kv":
                for k, v in b.get("items", []):
                    vr = v if isinstance(v, list) else [{"text": str(v)}]
                    out.append(self.para(self.runs([{"text": f"{k}: ", "bold": True}] + vr), after=40))
            elif t == "table":
                out.append(self.table(b))
        return "".join(out)


STYLES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {W_NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="pt-BR"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="0" w:after="80"/></w:pPr><w:rPr><w:b/><w:color w:val="{BLUE}"/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="280" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="{BLUE}"/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="220" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="{LIGHT}"/><w:sz w:val="23"/><w:szCs w:val="23"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>
<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
</w:styles>"""

NUMBERING = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering {W_NS}>
<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/>
<w:pPr><w:ind w:left="400" w:hanging="260"/></w:pPr></w:lvl></w:abstractNum>
<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>
<w:pPr><w:ind w:left="400" w:hanging="300"/></w:pPr></w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>"""


def main():
    spec = json.load(open(sys.argv[1], encoding="utf-8"))
    d = Doc()
    body = d.body(spec)
    footer_txt = escape(clean(spec.get("footer", "")))
    has_footer = bool(footer_txt)
    sect = ('<w:sectPr>' + ('<w:footerReference w:type="default" r:id="rIdF"/>' if has_footer else "")
            + '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>')
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W_NS}><w:body>{body}{sect}</w:body></w:document>')
    footer = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {W_NS}><w:p><w:pPr><w:jc w:val="right"/></w:pPr>'
              f'<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">{footer_txt} – página </w:t></w:r>'
              '<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="16"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="16"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
              '<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="16"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
              '<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="16"/></w:rPr><w:t>1</w:t></w:r>'
              '<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="16"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')
    rels = ['<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
            '<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>']
    if has_footer:
        rels.append('<Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>')
    for i, t in enumerate(d.links, start=1):
        rels.append(f'<Relationship Id="rIdL{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
                    f'Target="{escape(t, {chr(34): "&quot;"})}" TargetMode="External"/>')
    title = escape(clean(spec.get("title", "")))
    with zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                   '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
                   '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
                   + ('<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' if has_footer else "")
                   + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                   "</Types>")
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                   "</Relationships>")
        z.writestr("docProps/core.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
                   f"<dc:title>{title}</dc:title></cp:coreProperties>")
        z.writestr("word/_rels/document.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(rels) + "</Relationships>")
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/numbering.xml", NUMBERING)
        if has_footer:
            z.writestr("word/footer1.xml", footer)
    print(sys.argv[2])


if __name__ == "__main__":
    main()
