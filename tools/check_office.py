"""Confere arquivos gerados sem abri-los no Office: devolve um resumo em JSON (stdout).

  python check_office.py <caminho>     caminho = .docx, .xlsx, .zip ou pasta

- .docx: parágrafos, títulos, tabelas, links (e links relativos que não apontam para arquivo existente), texto vazio
- .xlsx: abas (linhas x colunas, cabeçalho), fórmulas HYPERLINK e alvos inexistentes, linha de total
- .zip:  integridade (CRC), número de arquivos, tamanho, pastas de primeiro nível, arquivos vazios
- pasta: arquivos por extensão, tamanho, arquivos vazios, e confere cada .docx/.xlsx/.zip de dentro
Só biblioteca padrão. Não executa nada do arquivo.
"""
import json
import os
import re
import sys
import zipfile
from collections import Counter
from urllib.parse import unquote
from xml.etree import ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
PR = '{http://schemas.openxmlformats.org/package/2006/relationships}'
MAX = 50 * 1024 * 1024


def _read(z, name):
    info = z.getinfo(name)
    if info.file_size > MAX:
        raise ValueError(f'{name} grande demais')
    return z.read(name)


def _target_ok(base_dir, target):
    t = unquote(target)
    if re.match(r'^[a-z]+:', t, re.I) and not re.match(r'^[a-z]:[\\/]', t, re.I):
        return True  # URL / mailto: não confere
    p = t if os.path.isabs(t) else os.path.join(base_dir, t)
    return os.path.exists(os.path.normpath(p))


def check_docx(path):
    base = os.path.dirname(os.path.abspath(path))
    with zipfile.ZipFile(path) as z:
        doc = ET.fromstring(_read(z, 'word/document.xml'))
        rels = {}
        if 'word/_rels/document.xml.rels' in z.namelist():
            for r in ET.fromstring(_read(z, 'word/_rels/document.xml.rels')).iter(PR + 'Relationship'):
                rels[r.get('Id')] = (r.get('Target'), r.get('TargetMode'))
    paras = list(doc.iter(W + 'p'))
    text = lambda p: ''.join(t.text or '' for t in p.iter(W + 't'))
    heads = []
    for p in paras:
        st = p.find(f'{W}pPr/{W}pStyle')
        if st is not None and re.match(r'(?i)heading|t[ií]tulo|title', st.get(W + 'val') or ''):
            heads.append(text(p)[:90])
    links = list(doc.iter(W + 'hyperlink'))
    broken = []
    for h in links:
        rid = h.get(R + 'id')
        if rid and rid in rels and rels[rid][1] == 'External' and not _target_ok(base, rels[rid][0]):
            broken.append(rels[rid][0])
    words = sum(len(text(p).split()) for p in paras)
    tables = list(doc.iter(W + 'tbl'))
    return {
        'tipo': 'docx', 'paragrafos': len(paras), 'palavras': words, 'paginas_estimadas': max(1, round(words / 450)),
        'titulos': heads[:40], 'tabelas': len(tables),
        'linhas_de_tabela': sum(len(list(t.iter(W + 'tr'))) for t in tables),
        'links': len(links), 'links_quebrados': broken[:20] or None, 'n_links_quebrados': len(broken) or None,
    }


def _shared(z):
    if 'xl/sharedStrings.xml' not in z.namelist():
        return []
    out = []
    for si in ET.fromstring(_read(z, 'xl/sharedStrings.xml')).iter(S + 'si'):
        out.append(''.join(t.text or '' for t in si.iter(S + 't')))
    return out


def _col(ref):
    m = re.match(r'([A-Z]+)', ref or '')
    n = 0
    for ch in (m.group(1) if m else 'A'):
        n = n * 26 + ord(ch) - 64
    return n


def check_xlsx(path):
    base = os.path.dirname(os.path.abspath(path))
    with zipfile.ZipFile(path) as z:
        ss = _shared(z)
        wb = ET.fromstring(_read(z, 'xl/workbook.xml'))
        rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(_read(z, 'xl/_rels/workbook.xml.rels')).iter(PR + 'Relationship')}
        sheets = []
        for sh in wb.iter(S + 'sheet'):
            target = rels.get(sh.get(R + 'id'), '')
            name = 'xl/' + target.lstrip('/').replace('xl/', '') if not target.startswith('xl/') else target
            if name not in z.namelist():
                continue
            root = ET.fromstring(_read(z, name))
            rows = list(root.iter(S + 'row'))
            maxc = 0
            first, last = [], []
            links = broken = 0
            bad = []
            for i, row in enumerate(rows):
                vals = []
                for c in row.iter(S + 'c'):
                    maxc = max(maxc, _col(c.get('r')))
                    v = c.find(S + 'v')
                    f = c.find(S + 'f')
                    val = v.text if v is not None else ''
                    if c.get('t') == 's' and val.isdigit() and int(val) < len(ss):
                        val = ss[int(val)]
                    if c.get('t') == 'inlineStr':
                        val = ''.join(t.text or '' for t in c.iter(S + 't'))
                    if f is not None and f.text and f.text.upper().startswith('HYPERLINK('):
                        links += 1
                        m = re.match(r'(?i)HYPERLINK\("([^"]+)"', f.text)
                        if m and not _target_ok(base, m.group(1)):
                            broken += 1
                            if len(bad) < 10:
                                bad.append(m.group(1))
                    vals.append(val)
                if i == 0:
                    first = vals
                last = vals
            total = last if any(re.match(r'(?i)^total', str(x or '')) for x in last) else None
            sheets.append({'aba': sh.get('name'), 'linhas': len(rows), 'colunas': maxc, 'cabecalho': [str(x)[:30] for x in first[:15]],
                           'links': links or None, 'links_quebrados': bad or None, 'n_links_quebrados': broken or None,
                           'linha_total': [str(x)[:20] for x in total] if total else None})
    return {'tipo': 'xlsx', 'abas': sheets}


def check_zip(path):
    with zipfile.ZipFile(path) as z:
        bad = z.testzip()
        infos = z.infolist()
        files = [i for i in infos if not i.is_dir()]
        top = Counter(i.filename.split('/')[0] for i in files)
        return {'tipo': 'zip', 'integro': bad is None, 'primeiro_com_erro': bad, 'arquivos': len(files),
                'mb': round(sum(i.file_size for i in files) / 1048576, 2), 'mb_compactado': round(os.path.getsize(path) / 1048576, 2),
                'primeiro_nivel': dict(top.most_common(15)), 'vazios': [i.filename for i in files if i.file_size == 0][:10] or None}


def check_dir(path):
    ext = Counter()
    size = 0
    empty = []
    inner = []
    n = 0
    for root, _dirs, files in os.walk(path):
        for f in files:
            p = os.path.join(root, f)
            n += 1
            s = os.path.getsize(p)
            size += s
            ext[os.path.splitext(f)[1].lower() or '(sem)'] += 1
            if s == 0:
                empty.append(os.path.relpath(p, path))
            if os.path.splitext(f)[1].lower() in ('.docx', '.xlsx') and root == path and len(inner) < 6:
                inner.append({'arquivo': f, **check(p)})
    return {'tipo': 'pasta', 'arquivos': n, 'mb': round(size / 1048576, 2), 'por_extensao': dict(ext.most_common(12)),
            'vazios': empty[:10] or None, 'documentos': inner or None}


def check(path):
    try:
        if os.path.isdir(path):
            return check_dir(path)
        low = path.lower()
        if low.endswith('.docx'):
            return check_docx(path)
        if low.endswith(('.xlsx', '.xlsm')):
            return check_xlsx(path)
        if low.endswith('.zip'):
            return check_zip(path)
        return {'tipo': 'outro', 'kb': round(os.path.getsize(path) / 1024, 1)}
    except Exception as e:  # noqa: BLE001
        return {'erro': f'{type(e).__name__}: {e}'}


if __name__ == '__main__':
    # -I ignora PYTHONIOENCODING: grava UTF-8 direto no stdout
    sys.stdout.buffer.write(json.dumps(check(sys.argv[1]), ensure_ascii=False).encode('utf-8'))
