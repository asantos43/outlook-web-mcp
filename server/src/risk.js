// Análise de risco (spam, phishing, malware) só com os dados do e-mail: nada é executado, nada sai da máquina.
// Cada sinal tem peso; a soma (até 100) vira o nível: alto ≥ 60, médio ≥ 30, baixo < 30.
// Os sinais são explicados em português para o usuário decidir; mover para o lixo eletrônico é sempre ação separada.
import { extname } from 'node:path';

// ---------- anexos ----------

// Executam código ao abrir (Windows) ou servem só para esconder executáveis.
export const DANGEROUS_EXT = new Set(['.exe', '.scr', '.com', '.pif', '.bat', '.cmd', '.vbs', '.vbe', '.js', '.jse', '.wsf', '.wsh', '.hta',
  '.ps1', '.psm1', '.msi', '.msix', '.msp', '.appx', '.appxbundle', '.lnk', '.jar', '.reg', '.cpl', '.dll', '.sys', '.chm', '.inf', '.scf',
  '.application', '.gadget', '.msc', '.xll', '.one', '.url', '.website', '.settingcontent-ms', '.library-ms', '.sct', '.xbap', '.iqy', '.slk']);
// Contêineres de disco: muito usados para driblar a marca "baixado da internet".
export const DISK_EXT = new Set(['.iso', '.img', '.vhd', '.vhdx']);
export const MACRO_EXT = new Set(['.docm', '.dotm', '.xlsm', '.xltm', '.xlam', '.pptm', '.potm', '.ppsm', '.sldm']);
export const ARCHIVE_EXT = new Set(['.zip', '.7z', '.rar', '.tar', '.tgz', '.gz', '.bz2', '.tbz2', '.xz', '.txz', '.cab', '.iso', '.img']);
const DOC_LIKE = /\.(pdf|docx?|xlsx?|pptx?|txt|jpe?g|png|gif|csv|rtf|odt|zip)$/i;

const sig = (pts, code, msg) => ({ pts, code, msg });
const hostOf = (u) => { try { return new URL(u).hostname.toLowerCase(); } catch { return null; } };

// Pelo nome (extensão, extensão dupla, caracteres de controle de direção).
export function nameRisk(name) {
  const n = String(name || ''), out = [];
  const lower = n.toLowerCase(), ext = extname(lower);
  if (/[‪-‮⁦-⁩]/.test(n)) out.push(sig(70, 'rtlo', `nome com caractere que inverte o texto (disfarça a extensão real): "${n}"`));
  if (DANGEROUS_EXT.has(ext)) out.push(sig(70, 'exec', `anexo executável/script (${ext})`));
  if (DISK_EXT.has(ext)) out.push(sig(45, 'disk', `imagem de disco (${ext}): formato usado para esconder executáveis`));
  if (MACRO_EXT.has(ext)) out.push(sig(30, 'macro_ext', `documento com macros (${ext})`));
  const base = lower.slice(0, lower.length - ext.length);
  if ((DANGEROUS_EXT.has(ext) || ARCHIVE_EXT.has(ext) || ext === '.html' || ext === '.htm') && DOC_LIKE.test(base))
    out.push(sig(40, 'double_ext', `extensão dupla: "${n}" parece documento mas é ${ext}`));
  if (/\s{5,}\.\w+$/.test(n)) out.push(sig(30, 'padded', 'nome com muitos espaços antes da extensão (esconde a extensão)'));
  if (ext === '.html' || ext === '.htm' || ext === '.shtml' || ext === '.svg') out.push(sig(15, 'html_att', `anexo ${ext}: abre no navegador (comum em phishing)`));
  return out;
}

const has = (buf, s) => buf.indexOf(Buffer.from(s, 'latin1')) >= 0;

// Pelo conteúdo (bytes): o que o arquivo realmente é, independentemente do nome.
export function contentRisk(buf, name) {
  const out = [], ext = extname(String(name || '').toLowerCase());
  if (!buf || !buf.length) return out;
  const head = Buffer.alloc(8); buf.copy(head, 0, 0, 8);    // arquivos minúsculos: completa com zeros
  if (head[0] === 0x4d && head[1] === 0x5a && !['.exe', '.dll', '.scr', '.com', '.sys', '.cpl', '.msi'].includes(ext))
    out.push(sig(80, 'pe_disguised', `é um programa do Windows (cabeçalho MZ) com nome de ${ext || 'arquivo comum'}`));
  if (head.readUInt32LE(0) === 0x0000004c && ext !== '.lnk') out.push(sig(70, 'lnk_disguised', 'é um atalho do Windows (.lnk) disfarçado'));
  const isPdf = head.toString('latin1', 0, 5) === '%PDF-';
  if (isPdf) {
    const js = has(buf, '/JavaScript') || has(buf, '/JS ') || has(buf, '/JS(') || has(buf, '/JS<');
    if (js) out.push(sig(35, 'pdf_js', 'PDF com JavaScript embutido'));
    if (has(buf, '/Launch')) out.push(sig(50, 'pdf_launch', 'PDF que tenta abrir um programa (/Launch)'));
    if (has(buf, '/EmbeddedFile')) out.push(sig(20, 'pdf_embedded', 'PDF com arquivo embutido'));
    if (js && has(buf, '/OpenAction')) out.push(sig(15, 'pdf_autorun', 'PDF executa ação ao abrir (/OpenAction)'));
  }
  const isZip = head[0] === 0x50 && head[1] === 0x4b;
  if (isZip && ['.docx', '.xlsx', '.pptx'].includes(ext) && has(buf, 'vbaProject.bin'))
    out.push(sig(35, 'macro_hidden', `contém macros (vbaProject.bin) apesar da extensão ${ext}`));
  if (isZip && MACRO_EXT.has(ext) && has(buf, 'vbaProject.bin')) out.push(sig(10, 'macro', 'macros presentes'));
  const isOle = head.readUInt32LE(0) === 0xe011cfd0;
  if (isOle && (has(buf, '_VBA_PROJECT') || has(buf, 'VBA'))) {
    if (/\.(doc|xls|ppt)$/.test(ext)) out.push(sig(30, 'macro_ole', `documento antigo (${ext}) com macros`));
    else out.push(sig(40, 'ole_disguised', 'documento Office antigo com macros disfarçado com outra extensão'));
  }
  if (head.toString('latin1', 0, 5) === '{\\rtf' && (has(buf, '\\objdata') || has(buf, '\\objupdate')))
    out.push(sig(45, 'rtf_object', 'RTF com objeto embutido (técnica de exploração conhecida)'));
  const looksHtml = /\.(s?html?|svg)$/.test(ext) || /^\s*<(!doctype html|html|svg)/i.test(buf.subarray(0, 200).toString('latin1'));
  if (looksHtml && buf.length < 5 * 1024 * 1024) {
    const t = buf.toString('utf8');
    if (/type\s*=\s*["']?password/i.test(t)) out.push(sig(60, 'html_password', 'página anexada pede senha (phishing de credenciais)'));
    else if (/<form\b/i.test(t)) out.push(sig(30, 'html_form', 'página anexada com formulário'));
    if (/\batob\s*\(|unescape\s*\(|String\.fromCharCode\s*\(|eval\s*\(/i.test(t)) out.push(sig(35, 'html_obfuscated', 'página anexada com código ofuscado'));
    if (/(window|document|top)\.location(\.href)?\s*=|http-equiv\s*=\s*["']?refresh/i.test(t)) {
      // destino do redirecionamento (scan.js alivia quando é o "anexo grande" do próprio remetente)
      const target = /url\s*=\s*['"]?(https?:\/\/[^'"\s>]+)/i.exec(t)?.[1] || /location(?:\.href)?\s*=\s*['"](https?:\/\/[^'"]+)/i.exec(t)?.[1];
      out.push({ ...sig(20, 'html_redirect', 'página anexada redireciona para outro site'), target: target ? hostOf(target) : undefined,
        only_link: !/<form\b|type\s*=\s*["']?password|<script\b/i.test(t) && t.length < 4000 });
    }
    if (/\.svg$/.test(ext) && /<script\b/i.test(t)) out.push(sig(45, 'svg_script', 'imagem SVG com script'));
  }
  return out;
}

// ---------- cabeçalhos ----------

const domainOf = (addr) => String(addr || '').toLowerCase().replace(/.*@/, '').replace(/[>\s].*$/, '').trim();
// Domínio "registrável" aproximado (sem lista pública de sufixos): últimas 2 partes, ou 3 em .com.br/.co.uk etc.
export function baseDomain(d) {
  const p = String(d || '').toLowerCase().split('.').filter(Boolean);
  if (p.length <= 2) return p.join('.');
  const two = p.slice(-2).join('.');
  return /^(com|net|org|gov|edu|co|ac|adv|art|eng|ind|jus|med|mil|ong)\.[a-z]{2}$/.test(two) ? p.slice(-3).join('.') : two;
}

function lev(a, b) {
  if (Math.abs(a.length - b.length) > 3) return 9;
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i, ...Array(b.length).fill(0)]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++)
    d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[a.length][b.length];
}
// Parecido com um domínio conhecido sem ser ele (orioncapitaI.com.br, orion-capital.com.br, orioncapital.com.br.xyz.com).
export function lookalike(domain, known) {
  const d = baseDomain(domain);
  for (const k of known) {
    const kb = baseDomain(k);
    if (!kb || d === kb) continue;
    const dl = d.split('.')[0], kl = kb.split('.')[0];
    if (dl.length >= 5 && (lev(dl, kl) <= 2 || dl.replace(/[-_.]/g, '') === kl)) return kb;
    if (String(domain).toLowerCase().includes(kb + '.')) return kb;    // marca como subdomínio de outro domínio
  }
  return null;
}

const hdr = (headers, key) => (headers || []).filter((h) => h.key === key).map((h) => String(h.value || ''));

// Veredito do Microsoft 365 + autenticação (SPF/DKIM/DMARC) + coerência de remetente.
// Plataformas que enviam e-mail em nome de empresas (ERP, faturamento, cobrança, atendimento).
export const SEND_PLATFORMS = /(^|\.)(netsuite\.com|sent-via\.netsuite\.com|salesforce\.com|zendesk\.com|freshdesk\.com|hubspot(email)?\.(com|net)|sendgrid\.net|amazonses\.com|mailgun\.org|sparkpostmail\.com|mandrillapp\.com|omie\.com\.br|contaazul\.com|nibo\.com\.br|bling\.com\.br|iugu\.com|asaas\.com|vindi\.com\.br|totvs\.com(\.br)?|sap\.com|quickbooks\.com|intuit\.com|xero\.com|stripe\.com)$/i;
const authOk = (info) => info.dmarc === 'pass' || info.dmarc === 'bestguesspass' || (info.spf === 'pass' && info.dkim === 'pass');

export function headerRisk(p, { ownDomains = [] } = {}) {
  const out = [], info = {};
  const headers = p.headers || [];
  const auth = hdr(headers, 'authentication-results').join(' ; ').toLowerCase();
  const pick = (re) => (re.exec(auth) || [])[1];
  info.spf = pick(/\bspf=(\w+)/); info.dkim = pick(/\bdkim=(\w+)/); info.dmarc = pick(/\bdmarc=(\w+)/); info.compauth = pick(/\bcompauth=(\w+)/);
  const fr = hdr(headers, 'x-forefront-antispam-report').join(';');
  const ms = hdr(headers, 'x-microsoft-antispam').join(';');
  const field = (s, k) => (new RegExp(`(?:^|;)\\s*${k}:([^;]*)`, 'i').exec(s) || [])[1]?.trim();
  info.scl = Number(field(fr, 'SCL') ?? hdr(headers, 'x-ms-exchange-organization-scl')[0] ?? NaN);
  if (isNaN(info.scl)) delete info.scl;
  info.sfv = field(fr, 'SFV'); info.cat = field(fr, 'CAT'); info.bcl = Number(field(ms, 'BCL') ?? NaN);
  if (isNaN(info.bcl)) delete info.bcl;
  for (const k of Object.keys(info)) if (info[k] == null) delete info[k];

  // veredito da Microsoft (o mais forte de todos os sinais)
  const cat = String(info.cat || '').toUpperCase();
  if (/PHSH|HPHSH|HPHISH|GIMP|UIMP|DIMP|SPOOF/.test(cat)) out.push(sig(60, 'ms_phish', `Microsoft classificou como phishing/falsificação (CAT:${cat})`));
  if (/MALW/.test(cat)) out.push(sig(80, 'ms_malware', 'Microsoft classificou como malware (CAT:MALW)'));
  if (/^(SPM|HSPM)$/.test(cat) || String(info.sfv || '').toUpperCase() === 'SPM') out.push(sig(40, 'ms_spam', `Microsoft classificou como spam (SFV:${info.sfv || '-'} CAT:${cat || '-'})`));
  if (info.scl >= 5 && !out.some((s) => s.code === 'ms_spam')) out.push(sig(30, 'scl', `nota de spam alta (SCL ${info.scl})`));
  if (info.bcl >= 7) out.push(sig(10, 'bulk', `e-mail em massa (BCL ${info.bcl})`));

  // autenticação
  if (info.dmarc === 'fail') out.push(sig(35, 'dmarc_fail', 'DMARC falhou: o domínio do remetente não autoriza este envio'));
  if (info.compauth === 'fail') out.push(sig(25, 'compauth_fail', 'autenticação composta da Microsoft falhou'));
  if (info.spf === 'fail') out.push(sig(20, 'spf_fail', 'SPF falhou'));
  else if (info.spf === 'softfail') out.push(sig(10, 'spf_softfail', 'SPF com falha leve (softfail)'));
  if (info.dkim === 'fail') out.push(sig(10, 'dkim_fail', 'assinatura DKIM inválida'));

  // remetente
  const from = p.from || {}, fromDom = domainOf(from.address);
  info.from_domain = fromDom || undefined;
  const own = ownDomains.map((d) => d.toLowerCase());
  const isOwn = own.some((d) => baseDomain(fromDom) === baseDomain(d));
  const name = String(from.name || '');
  const nameAddr = /[\w.+-]+@[\w-]+(\.[\w-]+)+/.exec(name)?.[0];
  const rt = (p.replyTo || [])[0]?.address;
  // "enviado em nome de": plataforma de faturamento/ERP conhecida, autenticada, e as respostas vão para o próprio dono do endereço exibido
  const onBehalf = nameAddr && rt && SEND_PLATFORMS.test(fromDom) && authOk(info)
    && baseDomain(domainOf(rt)) === baseDomain(domainOf(nameAddr));
  if (nameAddr && domainOf(nameAddr) !== fromDom) {
    if (onBehalf) out.push(sig(5, 'on_behalf', `enviado por ${fromDom} em nome de ${nameAddr} (plataforma de faturamento autenticada)`));
    else out.push(sig(35, 'display_spoof', `nome de exibição mostra outro endereço (${nameAddr}) mas o e-mail vem de ${fromDom}`));
  }
  const brand = own.map((d) => baseDomain(d).split('.')[0]).find((b) => b.length >= 4 && name.toLowerCase().replace(/\s/g, '').includes(b));
  // aviso do próprio Microsoft 365 para o seu tenant ("Microsoft on behalf of <sua empresa>"), autenticado: não é imitação
  const msTenant = /(^|\.)(microsoft|microsoftonline|office365|office|sharepointonline)\.com$/.test(fromDom) && /on behalf of/i.test(name) && authOk(info);
  if (brand && !isOwn && !msTenant) out.push(sig(30, 'brand_name', `nome de exibição usa "${brand}" mas o e-mail vem de fora (${fromDom})`));
  // nome de exibição de marca/órgão conhecido, enviado de domínio que não é dela (conta invadida passa no DMARC)
  const imp = BRAND_SENDERS.find((b) => b.name.test(name) && !b.domains.test(fromDom));
  if (imp) out.push(sig(45, 'brand_spoof', `nome de exibição "${name}" imita ${imp.label}, mas o e-mail vem de ${fromDom}`));
  const like = fromDom && lookalike(fromDom, own);
  if (like) out.push(sig(55, 'lookalike', `domínio ${fromDom} imita ${like}`));
  if (/(^|\.)xn--/.test(fromDom)) out.push(sig(25, 'punycode_from', `domínio do remetente com caracteres internacionais disfarçados (${fromDom})`));
  if (isOwn && info.dmarc && info.dmarc !== 'pass' && info.dmarc !== 'bestguesspass' && info.dmarc !== 'none')
    out.push(sig(40, 'own_spoof', 'diz vir do seu próprio domínio, mas não passou na autenticação'));
  if (rt && fromDom && !onBehalf && baseDomain(domainOf(rt)) !== baseDomain(fromDom)) {
    const free = /^(gmail|hotmail|outlook|live|yahoo|icloud|proton|protonmail|uol|bol|terra|ig)\./.test(domainOf(rt));
    out.push(sig(free ? 30 : 20, 'reply_to', `respostas vão para outro domínio (${domainOf(rt)})${free ? ', um e-mail gratuito' : ''}`));
  }
  return { signals: out, info };
}

// ---------- links ----------

const SHORTENERS = /^(bit\.ly|tinyurl\.com|t\.co|goo\.gl|ow\.ly|is\.gd|buff\.ly|rebrand\.ly|cutt\.ly|shorturl\.at|rb\.gy|t\.ly|s\.id|tiny\.cc|encurtador\.com\.br|abre\.ai)$/i;
const BRANDS = [
  { re: /microsoft|office ?365|outlook|onedrive|sharepoint|teams/i, ok: /(^|\.)(microsoft|office|office365|live|outlook|sharepoint|onedrive|microsoftonline|msft|azure|windows|cloud\.microsoft|sharepointonline)\.(com|net)$|\.sharepoint\.com$|(^|\.)cloud\.microsoft$/i },
  { re: /docusign/i, ok: /(^|\.)docusign\.(com|net)$/i },
  { re: /adobe|acrobat/i, ok: /(^|\.)adobe\.com$/i },
  { re: /itaú|itau|bradesco|santander|banco do brasil|caixa econ|nubank|inter\b|btg/i, ok: /(^|\.)(itau|bradesco|santander|bb|caixa|nubank|bancointer|btgpactual)\.com(\.br)?$/i },
];

// Links de proteção (Safe Links do Microsoft 365, Proofpoint…) escondem o destino real: desembrulha.
export function unwrapUrl(u) {
  try {
    const url = new URL(u);
    if (/safelinks\.protection\.outlook\.com$/i.test(url.hostname) && url.searchParams.get('url')) return unwrapUrl(url.searchParams.get('url'));
    if (/urldefense\.(com|proofpoint\.com)$/i.test(url.hostname)) {
      const m = /__(https?:\/\/[^_]+)__/.exec(u); if (m) return m[1];
      if (url.searchParams.get('u')) return url.searchParams.get('u').replace(/-/g, '%').replace(/_/g, '/');
    }
    return u;
  } catch { return u; }
}

export function extractLinks(html) {
  const out = [];
  const re = /<a\b[^>]*?href\s*=\s*(["'])(.*?)\1[^>]*>([\s\S]*?)<\/a>/gi;
  for (let m; (m = re.exec(String(html || ''))) && out.length < 300;) {
    const text = m[3].replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
    out.push({ href: m[2].replace(/&amp;/g, '&').trim(), text });
  }
  return out;
}


// Redirecionadores de rastreamento de cliques (e-mail marketing/transacional): o destino real fica escondido, mas não é golpe por si.
export const CLICK_TRACKERS = /(^|\.)(awstrack\.me|sendgrid\.net|list-manage\.com|rs6\.net|hubspotlinks\.com|hs-sites\.com|mandrillapp\.com|mailgun\.org|sparkpostmail\.com|exct\.net|mailchi\.mp|clicks\.mlsend\.com|rdstation\.com\.br|cmail\d+\.com|createsend\d*\.com)$/i;
// mesmo dono: mesmo domínio-base ou mesma marca no primeiro rótulo (zeta.com.br ↔ zetatelecom.com.br)
export const sameOwner = (host, fromDomain) => {
  if (!host || !fromDomain) return false;
  const a = baseDomain(host), b = baseDomain(fromDomain);
  if (a === b) return true;
  const x = a.split('.')[0], y = b.split('.')[0];
  return Math.min(x.length, y.length) >= 4 && (x.startsWith(y) || y.startsWith(x));
};

export function linkRisk(links, { text = '', ownDomains = [], fromDomain = '' } = {}) {
  const out = [], bad = [], domains = new Set();
  const add = (pts, code, msg, href) => { if (!out.some((s) => s.code === code)) out.push(sig(pts, code, msg)); if (href && bad.length < 8) bad.push({ motivo: code, link: href.slice(0, 200) }); };
  for (const l of links) {
    const href = unwrapUrl(l.href);
    if (/^javascript:/i.test(href)) { add(40, 'js_link', 'link que executa script', href); continue; }
    if (/^data:/i.test(href)) { add(40, 'data_link', 'link com conteúdo embutido (data:)', href); continue; }
    if (!/^https?:/i.test(href)) continue;
    const host = hostOf(href); if (!host) continue;
    domains.add(baseDomain(host));
    if (/^\d{1,3}(\.\d{1,3}){3}$/.test(host) || host.startsWith('[')) add(30, 'ip_link', `link para endereço IP (${host})`, href);
    if (/(^|\.)xn--/.test(host)) add(30, 'punycode_link', `link com domínio internacional disfarçado (${host})`, href);
    if (SHORTENERS.test(host)) add(15, 'shortener', `link encurtado (${host}) esconde o destino`, href);
    if (/^https?:\/\/[^/]*@/i.test(href)) add(35, 'userinfo_link', 'link com "@" antes do domínio (engana a leitura)', href);
    if (/\.(exe|scr|js|vbs|hta|msi|iso|img|lnk|bat|cmd|ps1|jar)(\?|#|$)/i.test(href)) add(40, 'exe_link', 'link baixa um executável', href);
    // texto do link mostra um domínio, destino é outro
    const shown = /(?:https?:\/\/)?((?:[a-z0-9-]+\.)+[a-z]{2,})(?:[/:?#]|$)/i.exec(l.text || '')?.[1]?.toLowerCase();
    if (shown && /\.[a-z]{2,}$/.test(shown) && baseDomain(shown) !== baseDomain(host) && !/safelinks|urldefense/.test(host) && !CLICK_TRACKERS.test(host))
      add(45, 'mismatch', `texto do link mostra ${shown} mas leva a ${host}`, href);
    const like = lookalike(host, ownDomains);
    if (like) add(50, 'lookalike_link', `link para ${host}, que imita ${like}`, href);
  }
  // marca citada no texto + link de login fora do domínio da marca
  const all = `${text} ${links.map((l) => l.text).join(' ')}`;
  for (const b of BRANDS) {
    if (!b.re.test(all)) continue;
    const off = links.map((l) => unwrapUrl(l.href)).filter((h) => /^https?:/i.test(h)).find((h) => {
      let host, rest; try { const u = new URL(h); host = u.hostname.toLowerCase(); rest = u.pathname + u.search; } catch { return false; }
      // a palavra de login no caminho (não no domínio: "luzcontabil" tem "conta"); link para o próprio remetente não conta
      return !b.ok.test(host) && !sameOwner(host, fromDomain) && !CLICK_TRACKERS.test(host)
        && /log ?in|sign ?in|\bentrar\b|\bacess[aeo]r?\b|verifi|senha|password|account|\bconta\b|\bauth/i.test(rest);
    });
    if (off) add(35, 'brand_login', `cita ${b.re.source.split('|')[0]} mas o link de acesso vai para ${hostOf(off)}`, off);
  }
  return { signals: out, links: bad, link_count: links.length, link_domains: domains.size };
}

// ---------- texto ----------

// Remetentes que golpes imitam pelo nome de exibição, com os domínios legítimos de cada um.
const BRAND_SENDERS = [
  { label: 'o Registro.br', name: /registro\s*\.?\s*br|nic\.?br/i, domains: /(^|\.)(registro\.br|nic\.br)$/ },
  { label: 'a Receita Federal', name: /receita\s+federal|e-?cac\b/i, domains: /(^|\.)gov\.br$/ },
  { label: 'um órgão do governo', name: /\b(detran|sefaz|prefeitura|minist[eé]rio|tribunal|serasa)\b/i, domains: /(^|\.)(gov\.br|jus\.br|serasa\.com\.br|serasaexperian\.com\.br)$/ },
  { label: 'os Correios', name: /\bcorreios\b/i, domains: /(^|\.)correios\.com\.br$/ },
  { label: 'a Microsoft', name: /\b(microsoft|office\s*365|outlook|onedrive|sharepoint)\b/i, domains: /(^|\.)(microsoft\.com|microsoftonline\.com|office\.com|sharepointonline\.com|office365\.com)$|\.onmicrosoft\.com$/ },
  { label: 'um banco', name: /\b(ita[uú]|bradesco|santander|banco do brasil|caixa econ[oô]mica|caixa (federal|tem)|(atendimento|gerenciador|internet banking|app) caixa|nubank|btg pactual)\b|^\W*caixa\b(?!\s+(de|postal))/i, domains: /(^|\.)(itau\.com\.br|itau-unibanco\.com\.br|itaubba\.com\.br|bradesco\.com\.br|santander\.com\.br|bb\.com\.br|caixa\.gov\.br|nubank\.com\.br|btgpactual\.com)$/ },
  { label: 'a DocuSign', name: /docusign/i, domains: /(^|\.)docusign\.(net|com)$/ },
];
const CUES = [
  [/(confirm|verifi|valid|atualiz)\w* (sua|seus|a sua|your) (conta|senha|dados|credenciais|account|password|identity)/i, 15, 'pede para confirmar conta/senha'],
  [/(caixa de (correio|e-?mail)|mailbox) (est[aá] )?(cheia|full|quase cheia)|cota de e-?mail/i, 20, 'aviso de "caixa cheia" (golpe comum)'],
  [/(senha|password) (expira|expirou|will expire|expired)/i, 20, 'aviso de senha expirando (golpe comum)'],
  [/(alter|mud|troc)\w* (de |da |dos )?(dados|conta|chave) banc[aá]ri|(new|updated|change of) bank (details|account)|nova conta (para|de) (pagamento|dep[oó]sito)/i, 30, 'pede mudança de dados bancários (fraude de pagamento)'],
  [/(urgente|imediatamente|em at[eé] 24 ?h|nas pr[oó]ximas \d+ ?horas|within 24 hours|immediately|suspen(s|d)\w* (da|de|sua|your)? ?(conta|account))/i, 10, 'tom de urgência ou ameaça de suspensão'],
  [/(gift ?card|cart[aã]o[- ]presente|bitcoin|criptomoeda|carteira cripto)/i, 20, 'pede pagamento em cartão-presente/cripto'],
  [/(voc[eê] (ganhou|foi sorteado)|you (have )?won|pr[eê]mio)/i, 15, 'promessa de prêmio'],
  // vistos ao vivo na pasta Phishing do usuário
  [/(overdue (statement|invoice|payment)|missing payment|past due|unpaid invoice|pagamento (em atraso|pendente|n[aã]o identificado)|fatura (em atraso|vencida))/i, 20, 'cobrança de pagamento atrasado (golpe comum de fatura falsa)'],
  [/(pontos|milhas|points|miles)\b.{0,40}(expir|vencem|v[aã]o vencer)/i, 20, 'aviso de pontos/milhas expirando (golpe comum)'],
  // visto ao vivo: falso "Registro BR" cobrando renovação de domínio
  [/(dom[ií]nio|domain)\b[\s\S]{0,120}(desativa|suspens|bloquei|expir|vencid|deactivat|suspend)/i, 25, 'aviso de domínio vencido/sendo desativado (golpe comum)'],
];
// "Segue em anexo" sem nenhum anexo: típico de golpe que leva ao link (ou cópia encaminhada sem o arquivo).
export const MENTIONS_ATTACHMENT = /(find (the )?attached|attached (is|are|document|invoice|file)|see attach|segue(m)? (em )?anexo|em anexo|arquivo anexo)/i;
export function textRisk(text) {
  const out = [];
  for (const [re, pts, msg] of CUES) if (re.test(String(text || ''))) out.push(sig(pts, 'text', msg));
  return out.slice(0, 4);
}

// ---------- cobrança "em nome de" entidade (sindicato, conselho, federação) vinda de outro domínio ----------
// Golpe comum contra empresas: cobrança de contribuição assistencial/sindical/confederativa em nome do sindicato
// (o boleto vem de um domínio que não é o da entidade citada, às vezes com CNPJ e razão social trocados).
const CONTRIB = /contribui[cç][aã]o\s+(assistencial|sindical|confederativa|negocial|associativa\s+patronal)|contribui[cç][aã]o\s+patronal|imposto\s+sindical/i;
const ENTITY = /\b(SESCON|SESCAP|SINDI[A-Z]{2,}|SIND[A-Z]{3,}|SEAAC|FECOMERCIO|FENACON|FIESP|CIESP|SECOVI|SINDUSCON|CRC|CRA|CORECON|CREA|OAB)(?:[-\s/]?[A-Z]{2})?\b/g;
export function entityRisk(text, fromDomain = '') {
  const t = String(text || ''), dom = String(fromDomain || '').toLowerCase();
  if (!CONTRIB.test(t) || !dom) return [];
  const ents = [...new Set([...t.matchAll(ENTITY)].map((m) => m[1]))];
  const foreign = ents.filter((e) => !dom.includes(e.toLowerCase()));
  if (ents.length && foreign.length === ents.length) {
    return [sig(45, 'entity_spoof', `cobra contribuição em nome de ${foreign.slice(0, 2).join('/')}, mas o e-mail vem de ${dom} (cobrança de contribuição sindical por terceiros é golpe comum: confirme no site oficial da entidade)`)];
  }
  if (!ents.length && !/\.org\.br$|\.gov\.br$/.test(dom)) return [sig(25, 'entity_spoof', `cobra contribuição sindical/assistencial vindo de ${dom}, que não é domínio de entidade`)];
  return [];
}

// ---------- empresa conhecida usada como remetente no assunto/nome, vinda de outro domínio ----------
// Exemplos do padrão: uma "fatura pendente" de operadora e um "valide sua chave" de banco, vindos de domínios sem relação
// com a marca (o segundo pede CNPJ, telefone e responsável pela conta por resposta). Só conta quando a marca aparece como
// quem escreve (nome, endereço, início do assunto, "fatura <marca>") E há pedido de pagamento/dados: research que só cita
// o banco não dispara.
const CLAIM_BRANDS = [
  { label: 'a Vivo', word: /\b(vivo|telef[oô]nica)\b/i, sub: ['vivo', 'telefonica'], domains: /(^|\.)(vivo\.com\.br|telefonica\.com\.br|telefonica\.com|vivo\.com)$/ },
  { label: 'a Claro', word: /\bclaro\b(?! que)/i, sub: ['claro'], domains: /(^|\.)(claro\.com\.br|claro\.com)$/ },
  { label: 'a TIM', word: /\bTIM\b/, sub: [], domains: /(^|\.)tim\.com\.br$/ },
  { label: 'o Banco do Brasil', word: /banco do brasil|\bBB\b[ \w-]{0,25}\b(empresas|digital)\b/i, sub: ['bancodobrasil', 'bbautoatendimento', 'bbempresas'], domains: /(^|\.)bb\.com\.br$/ },
  { label: 'o Itaú', word: /\bita[uú]\b(?! ?bba)/i, sub: [], domains: /(^|\.)(itau\.com\.br|itau-unibanco\.com\.br)$/ },
  { label: 'o Bradesco', word: /\bbradesco\b(?! bbi)/i, sub: ['bradesco'], domains: /(^|\.)bradesco\.com\.br$/ },
  { label: 'o Santander', word: /\bsantander\b/i, sub: ['santander'], domains: /(^|\.)(santander\.com\.br|santander\.com|santander\.us)$/ },
  { label: 'a Caixa', word: /\bcaixa (econ[oô]mica|federal|tem)\b/i, sub: ['caixaeconomica'], domains: /(^|\.)caixa\.gov\.br$/ },
  { label: 'o Nubank', word: /\bnubank\b/i, sub: ['nubank'], domains: /(^|\.)(nubank\.com\.br|nu\.com\.br)$/ },
  { label: 'os Correios', word: /\bcorreios\b/i, sub: ['correios'], domains: /(^|\.)correios\.com\.br$/ },
  { label: 'o Serasa', word: /\bserasa\b/i, sub: ['serasa'], domains: /(^|\.)(serasa\.com\.br|serasaexperian\.com\.br)$/ },
];
// pedido típico de golpe (convite/webinar co-patrocinado pela marca não conta: a marca só patrocina)
const CLAIM_ASK = /(fatura|pendente|vencid|boleto|chave|validar|valida[çc][ãa]o|confirm[\wÀ-ú]* ([\wÀ-ú]{1,7} ){0,2}(dados|informa)|atualiz[\wÀ-ú]* ([\wÀ-ú]{1,7} ){0,2}(dados|cadastr|informa)|(dados|informa[\wÀ-ú]*) ([\wÀ-ú]{1,7} ){0,3}atualizad|bloque|suspens|senha|token|a[çc][ãa]o necess)/i;
export function brandClaimRisk({ subject = '', text = '', fromName = '', fromAddress = '', fromDomain = '' } = {}) {
  const dom = String(fromDomain || '').toLowerCase(); if (!dom) return [];
  const flat = `${fromName} ${String(fromAddress).split('@')[0]}`.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z]/g, '');
  const subj = String(subject || ''), body = String(text || '').slice(0, 1500);
  for (const b of CLAIM_BRANDS) {
    if (b.domains.test(dom)) continue;
    const inName = b.sub.some((x) => flat.includes(x)) || b.word.test(fromName);
    const inSubject = b.word.test(subj) && CLAIM_ASK.test(subj);
    const inBody = new RegExp(`(fatura|conta)( digital)? (?:${b.word.source})|(?:${b.word.source}) (informa|empresas)`, b.word.flags).test(body);
    const inHead = b.word.test(body.trim().slice(0, 80));   // marca como cabeçalho da mensagem ("BB Autoatendimento | Empresas")
    if ((inName || inSubject || inBody || inHead) &&CLAIM_ASK.test(`${subj} ${body}`))
      return [{ ...sig(40, 'brand_claim', `fala em nome d${b.label.slice(0, 1) === 'a' ? 'a' : 'o'} ${b.label.replace(/^(a|o|os) /, '')}, mas o e-mail vem de ${dom}`), brand_domains: b.domains }];
  }
  return [];
}
// pede para responder com dados da empresa/da conta (engenharia social): "responda com CNPJ, telefone, responsável"
const ASKS_DATA = /(responda|envie|informe|preencha|retorne)\w*[\s\S]{0,160}\b(CNPJ|CPF|telefone|nome do respons[áa]vel|dados (abaixo|banc[áa]rios|da conta)|senha|token)\b[\s\S]{0,160}\b(CNPJ|CPF|telefone|respons[áa]vel|ag[êe]ncia|conta|senha|hor[áa]rio)/i;
export function asksDataRisk(text = '') {
  return ASKS_DATA.test(String(text).slice(0, 3000)) ? [sig(20, 'asks_data', 'pede para responder com dados da empresa ou da conta (CNPJ, telefone, responsável): banco e operadora não pedem isso por e-mail')] : [];
}

// ---------- guia de imposto / compra não pedida ----------
// Dois golpes que passavam com nota 0: guia de imposto mandada por um domínio que não é de governo, e "finalize o pagamento"
// de um serviço que ninguém pediu, cobrado por boleto de plataforma. Remetente que já escreveu antes (contador de verdade)
// é tratado em assessMessage.
// "DAS"/"GPS" só em maiúsculas ("seg a sex das 08h30" disparava); DCTF é declaração, não guia
const TAX_CI = /\b(PGDAS(-?D)?|DARF|Simples Nacional|guia de (arrecada[çc][ãa]o|recolhimento))\b/i;
const TAX_UP = /\b(DAS(-MEI)?|GPS)\b/;
const TAX = { test: (t) => TAX_CI.test(t) || TAX_UP.test(t) };
const PAYCUE = /(pagamento|pagar|vencimento|vencendo|vence hoje|data limite|boleto|c[óo]digo de barras|\bpix\b)/i;
const BUYCUE = /((finalize|conclua|complete)\w* (o |a |seu |sua )?(pagamento|pedido|compra|emiss[ãa]o)|s[óo] falta (um|mais um) passo|recebemos (o |seu )?pedido de (compra|emiss[ãa]o|renova[çc][ãa]o))/i;
// "boleto-proposta": o próprio texto diz que é oferta (pagar = aceitar) e que, sem pagamento, nada acontece. Não é dívida.
export const PROPOSAL = /(boleto|cobran[çc]a|pagamento|t[íi]tulo)[^.\n]{0,80}(refere|trata|corresponde)[^.\n]{0,20}(a )?(uma )?proposta|pagamento[^.\n]{0,60}significa(r[áa])? (a )?(sua )?aceit|n[ãa]o (dar[áa] causa|gera(r[áa])?|ensejar[áa]) (a )?protesto|(ser[áa]|ficar[áa]) baixad[oa] (automaticamente )?(no|ap[óo]s o) vencimento/i;
export function chargeRisk(text, fromDomain = '') {
  const t = String(text || ''), dom = String(fromDomain || '').toLowerCase(), out = [];
  if (!dom) return out;
  // além da sigla, precisa falar de imposto/guia (lista de debêntures com "vencimento" e tickers em maiúsculas disparava)
  if (TAX.test(t) && PAYCUE.test(t) && /(guia|imposto|tributo|apura[çc][ãa]o|arrecada[çc][ãa]o)/i.test(t) && !/(^|\.)gov(\.br)?$/.test(dom)) {
    out.push(sig(25, 'tax_guide', `guia de imposto (DAS/DARF/Simples) enviada por ${dom}, que não é órgão público: pague só pela guia gerada no portal oficial ou pelo seu contador`));
    if (/vinculad[oa] ao (seu )?CNPJ|receita\.fazenda\.gov\.br|\breceita federal\b/i.test(t)) out.push(sig(15, 'tax_gov_imitation', 'usa o nome/logo da Receita Federal sem vir de domínio do governo'));
  }
  if (BUYCUE.test(t) && /(boleto|vencimento|pagamento|R\$\s?\d)/i.test(t)) out.push(sig(20, 'unsolicited_charge', 'cobra a conclusão de uma compra/pedido: confirme se alguém da empresa fez esse pedido'));
  // não é rebaixado para remetente "conhecido": os lembretes da própria oferta contam como e-mails anteriores
  if (PROPOSAL.test(t)) out.push(sig(25, 'proposal_boleto', 'boleto-proposta: o texto diz que é uma oferta (pagar significa aceitar) e não uma dívida; sem pagamento, nada acontece'));
  return out;
}

// Repasse automático: o corpo começa no cabeçalho do e-mail encaminhado ("From: … Sent: …"). Quem enviou só repassa.
export const FORWARD_BLOCK = /^\W*(from|de):\s[\s\S]{0,300}?\b(sent|enviad[oa]|date|data):/i;

// ---------- nota final ----------

export function scoreOf(signals) {
  const score = Math.min(100, signals.reduce((s, x) => s + x.pts, 0));
  return { score, level: score >= 60 ? 'alto' : score >= 30 ? 'médio' : 'baixo' };
}

// ---------- compactado com senha de remetente conhecido ----------
// Zip com senha é truque comum de golpe, mas bancos e administradores mandam relatórios assim todo dia (visto ao vivo:
// relatórios diários zipados, risco 70 "alto"). O risco cai para "baixo" só quando TUDO vale:
// * o único sinal do anexo é a senha (nada perigoso nos nomes de dentro, nem limite estourado);
// * DMARC pass/bestguesspass, SCL ≤ 1 e nenhum veredito da Microsoft (phishing, spam, malware);
// * o mesmo endereço já mandou pelo menos PRIOR_MIN e-mails com anexo para esta caixa antes deste.
export const PRIOR_MIN = 3;
export const ENCRYPTED_SIGNAL = /^compactado com senha/;

export function onlyEncryptedRisk(risk) {
  return !!risk?.signals?.length && risk.signals.every((s) => ENCRYPTED_SIGNAL.test(String(s)));
}

// header: info de headerRisk (dmarc, scl…); headerSignals: sinais de headerRisk; prior: nº de e-mails anteriores com anexo.
export function senderTrust({ header = {}, headerSignals = [], prior = 0, from = '' } = {}) {
  const why = [];
  if (!/^(pass|bestguesspass)$/.test(header.dmarc || '')) why.push(`DMARC ${header.dmarc || 'ausente'}`);
  if (header.scl > 1) why.push(`SCL ${header.scl}`);
  // sinais de falsificação/veredito (não conta Reply-To nem "bulk", comuns em remetentes automáticos legítimos)
  const bad = headerSignals.filter((s) => /^(ms_|scl$|dmarc_fail|compauth_fail|spf_fail|display_spoof|brand_name|lookalike|punycode_from|own_spoof)/.test(s.code))
    .map((s) => s.code);
  if (bad.length) why.push(`sinais no cabeçalho: ${bad.join(', ')}`);
  if (!(prior >= PRIOR_MIN)) why.push(`só ${prior} e-mail(s) anterior(es) com anexo deste remetente (mínimo ${PRIOR_MIN})`);
  return { trusted: !why.length, from, dmarc: header.dmarc, prior, why: why.length ? why : undefined };
}

export function relaxEncryptedRisk(risk, trust) {
  if (!trust?.trusted || !onlyEncryptedRisk(risk)) return risk;
  return {
    score: 15, level: 'baixo',
    signals: [`compactado com senha, mas de remetente conhecido e autenticado (${trust.from}: DMARC ${trust.dmarc}, ` +
      `${trust.prior} e-mails anteriores com anexo). Sem a senha, o conteúdo não foi verificado.`],
    original: { score: risk.score, level: risk.level },
  };
}
