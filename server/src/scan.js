// Verificação de spam / phishing / malware (só leitura). Para cada e-mail: MIME original → cabeçalhos (veredito da Microsoft,
// SPF/DKIM/DMARC, remetente), links, texto e anexos (nome + bytes + conteúdo de compactados). Opcional: Microsoft Defender
// nos anexos, gravados numa pasta de quarentena. Nada é movido: o resultado sugere o que fazer e o usuário decide.
import { execFile } from 'node:child_process';
import { existsSync, mkdirSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { extname, join } from 'node:path';
import PostalMime from 'postal-mime';
import { listArchive } from './archive.js';
import { DIR } from './config.js';
import { safeName, stamp } from './files.js';
import { trustedEntry } from './registry.js';
import { ARCHIVE_EXT, CLICK_TRACKERS, MENTIONS_ATTACHMENT, PRIOR_MIN, asksDataRisk, brandClaimRisk, sameOwner, chargeRisk, contentRisk, extractLinks, headerRisk, linkRisk, nameRisk, scoreOf, entityRisk, senderTrust, textRisk, FORWARD_BLOCK } from './risk.js';


// ---------- Microsoft Defender ----------
export function mpCmdRunPath() {
  if (process.env.OUTLOOK_WEB_MCP_MPCMDRUN) return process.env.OUTLOOK_WEB_MCP_MPCMDRUN;
  if (process.platform !== 'win32') return null;
  const plat = join(process.env.ProgramData || 'C:\\ProgramData', 'Microsoft', 'Windows Defender', 'Platform');
  try {
    const vers = readdirSync(plat).filter((d) => existsSync(join(plat, d, 'MpCmdRun.exe')))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    if (vers.length) return join(plat, vers[vers.length - 1], 'MpCmdRun.exe');
  } catch { /* sem pasta de plataforma */ }
  const pf = join(process.env.ProgramFiles || 'C:\\Program Files', 'Windows Defender', 'MpCmdRun.exe');
  return existsSync(pf) ? pf : null;
}

// Varre uma pasta. Código 0 = limpo, 2 = ameaça encontrada. -DisableRemediation: só relata (a proteção em tempo real
// do Windows pode, por conta própria, apagar o arquivo antes; isso também conta como detecção).
export function defenderScan(dir) {
  const bin = mpCmdRunPath();
  if (!bin) return Promise.resolve({ error: 'Microsoft Defender (MpCmdRun.exe) não encontrado' });
  const own = process.env.OUTLOOK_WEB_MCP_MPCMDRUN_ARGS;   // testes: JSON com argumentos extras antes dos padrão
  const pre = own ? JSON.parse(own) : [];
  return new Promise((res) => {
    execFile(bin, [...pre, '-Scan', '-ScanType', '3', '-File', dir, '-DisableRemediation'], { windowsHide: true, timeout: 600000, maxBuffer: 8 * 1024 * 1024, encoding: 'utf8' },
      (e, out, err) => {
        const code = e ? (typeof e.code === 'number' ? e.code : -1) : 0;
        const txt = `${out || ''}\n${err || ''}`;
        // "Threat                  : Virus:DOS/EICAR_Test_File" seguido de "    file                : C:\...\x.com"
        const threats = [];
        for (const line of txt.split(/\r?\n/)) {
          let m = /^\s*Threat\s*:\s*(.+)$/i.exec(line);
          if (m && threats.length < 50) { threats.push({ threat: m[1].trim() }); continue; }
          m = /^\s*file\s*:\s*(.+)$/i.exec(line);
          if (m && threats.length) {
            const t = threats[threats.length - 1];
            (t.files ||= []).push(m[1].trim().split(/[\\/]/).pop());
            Object.defineProperty(t, 'paths', { value: [...(t.paths || []), m[1].trim()], enumerable: false, writable: true });   // interno (find_bills)
          }
        }
        if (code === 2 || threats.length) res({ infected: true, threats });
        else if (code === 0) res({ infected: false });
        else res({ error: `Defender: código ${code}${e?.code === 'ENOENT' ? ' (não encontrado)' : ''} ${txt.trim().split('\n').slice(-2).join(' ').slice(0, 200)}` });
      });
  });
}

// ---------- um e-mail ----------
export async function analyzeMime(buf, { ownDomains = [] } = {}) {
  const p = await PostalMime.parse(buf, { attachmentEncoding: 'arraybuffer' });
  const signals = [];
  const h = headerRisk(p, { ownDomains });
  signals.push(...h.signals);
  const links = extractLinks(p.html || '');
  if (!p.html && p.text) for (const m of p.text.matchAll(/https?:\/\/[^\s<>"')]+/g)) links.push({ href: m[0], text: '' });
  const bodyText = p.text || String(p.html || '').replace(/<[^>]+>/g, ' ');
  const l = linkRisk(links, { text: `${p.subject || ''} ${bodyText}`, ownDomains, fromDomain: h.info.from_domain });
  signals.push(...l.signals);
  signals.push(...textRisk(`${p.subject || ''}\n${bodyText}`));
  signals.push(...entityRisk(`${p.subject || ''}\n${bodyText}`, h.info.from_domain));
  signals.push(...chargeRisk(`${p.subject || ''}\n${bodyText}\n${p.html || ''}`, h.info.from_domain));
  if (!h.signals.some((s) => s.code === 'brand_spoof'))
    signals.push(...brandClaimRisk({ subject: p.subject, text: bodyText, fromName: p.from?.name, fromAddress: p.from?.address, fromDomain: h.info.from_domain }));
  // marca falada pelo remetente e link para fora do domínio dela (visto ao vivo: falsa fatura de operadora → domínio alheio)
  const claim = signals.find((s) => s.code === 'brand_claim');
  if (claim) {
    const off = links.map((x) => { try { return new URL(x.href).hostname.toLowerCase(); } catch { return null; } })
      .find((host) => host && !claim.brand_domains.test(host) && !sameOwner(host, h.info.from_domain) && !CLICK_TRACKERS.test(host) && !/safelinks\.protection\.outlook\.com$/.test(host));
    if (off) signals.push({ pts: 20, code: 'brand_claim_link', msg: `e o link leva para ${off}, que não é dessa empresa` });
  }
  signals.push(...asksDataRisk(bodyText));
  const authOk = /^(pass|bestguesspass)$/.test(h.info.dmarc || '') && !(h.info.scl > 1);
  const atts = [];
  for (const a of p.attachments || []) {
    const name = a.filename || (a.mimeType === 'message/rfc822' ? 'mensagem.eml' : 'sem-nome');
    const bytes = Buffer.from(a.content);
    let s = [...nameRisk(name), ...contentRisk(bytes, name)];
    // "anexo grande" virando link: HTML que só redireciona para o arquivo no site do próprio remetente
    const rd = s.find((x) => x.code === 'html_redirect');
    if (rd && authOk && rd.only_link && rd.target && s.every((x) => ['html_redirect', 'html_att'].includes(x.code))
      && (sameOwner(rd.target, h.info.from_domain) || ((/\.(my\.salesforce|sharepoint|box|egnyte)\.com$/.test(rd.target)) && rd.target.split('.')[0].startsWith(baseOf(h.info.from_domain)))))
      s = [{ pts: 0, code: 'html_link_file', msg: `é só um link para o arquivo em ${rd.target} (do próprio remetente)` }];
    atts.push({ name, bytes: bytes.length, content_type: a.mimeType, inline: a.disposition === 'inline' || undefined, buf: bytes, signals: s });
    // o mesmo problema em vários anexos (ex. dois .xls com macro de um questionário) conta uma vez só
    signals.push(...s.map((x) => ({ ...x, pts: signals.some((y) => y.code === x.code && y.att) ? 0 : x.pts, att: true, msg: `anexo ${name}: ${x.msg}` })));
  }
  if (!atts.some((x) => !x.inline) && MENTIONS_ATTACHMENT.test(bodyText) && signals.some((s) => s.code === 'text'))
    signals.push({ pts: 10, code: 'text', msg: 'fala de documento anexo, mas não há anexo' });
  // Remetente autenticado (DMARC ok) e a Microsoft não viu problema: sinais fracos (link de assinatura/rastreamento que
  // leva a outro domínio, tom de urgência, Reply-To) valem metade. Visto ao vivo: e-mail legítimo de um banco com
  // link da assinatura para o domínio de uma empresa irmã caía em "médio".
  // Não vale quando o remetente se passa por outro (conta invadida autentica normalmente: visto com falso "Registro BR").
  const trusted = /^(pass|bestguesspass)$/.test(h.info.dmarc || '') && !(h.info.scl > 1)
    && !signals.some((s) => /^ms_|^(brand_spoof|brand_name|display_spoof|lookalike)$/.test(s.code));
  if (trusted) for (const s of signals) if (['mismatch', 'text', 'reply_to', 'shortener'].includes(s.code)) s.pts = Math.round(s.pts / 2);
  const forwarded = FORWARD_BLOCK.test(bodyText);
  const trustedBy = applyTrustList(signals, h.info, p.from?.address, { forwarded });
  return { parsed: p, signals, header: h.info, headerSignals: h.signals, links: l, attachments: atts, forwarded, trusted_by: trustedBy || undefined };
}


// Lista de remetentes confiáveis (outlook_mark action "trust"): com DMARC ok e sem sinal de falsificação, os sinais de formato
// caem para no máximo 5 pontos. Os graves (executável, disfarce, Microsoft, falsificação, Defender) continuam inteiros.
const HARD = /^(exec|double_ext|pe_disguised|lnk_disguised|rtlo|ole_disguised|macro_hidden|svg_script|html_password|html_form|pdf_launch|pdf_js|rtf_object|disk|defender|ms_|brand_spoof|brand_name|display_spoof|entity_spoof|own_spoof|lookalike|punycode_from|dmarc_fail|spf_fail|compauth_fail|dkim_fail)/;
// o que um repasse legítimo provoca por si: o texto fala em nome de quem escreveu, e a resposta vai para o original
const RELAY_OWN = (s) => s.code === 'brand_claim' || (s.code === 'reply_to' && !/gratuito/.test(s.msg));
export function applyTrustList(signals, header, fromAddress, { forwarded = false } = {}) {
  const entry = trustedEntry(fromAddress);
  if (!entry || !/^(pass|bestguesspass)$/.test(header?.dmarc || '')) return null;
  if (signals.some((s) => /^(ms_|brand_spoof|display_spoof|entity_spoof|own_spoof|lookalike|punycode_from|dmarc_fail|compauth_fail)/.test(s.code))) return null;
  // confiar em quem REPASSA não vale para o conteúdo de terceiros: havendo qualquer outro sinal, nada é reduzido
  if (forwarded && signals.some((s) => s.pts > 0 && !s.trusted && !RELAY_OWN(s))) return null;
  for (const s of signals) if (!HARD.test(s.code) && !s.trusted && s.pts > 5) { s.pts = 5; s.trusted = true; s.msg += ` (remetente confiável: ${entry})`; }
  return entry;
}

// Compactados: lista o que tem dentro (sem extrair) para achar executáveis e senha.
async function inspectArchive(att, qdir) {
  mkdirSync(qdir, { recursive: true });
  const f = join(qdir, safeName(att.name, 100));
  writeFileSync(f, att.buf);
  const out = [];
  try {
    const l = await listArchive(f);
    if (l.error) return out;
    if (l.encrypted) out.push({ pts: 40, code: 'zip_password', msg: `anexo ${att.name}: compactado com senha (o antivírus não consegue ver dentro)` });
    for (const e of (l.entries || []).filter((x) => !x.dir)) {
      const s = nameRisk(e.name.split('/').pop());
      for (const x of s) out.push({ ...x, msg: `dentro de ${att.name}: ${e.name}: ${x.msg}` });
      if (out.length > 6) break;
    }
  } catch { /* arquivo ilegível: o Defender ainda vê */ }
  return out;
}

const baseOf = (d) => String(d || '').toLowerCase().split('.').filter((x) => !/^(com|net|org|gov|br|co|us|uk)$/.test(x)).pop() || '';

export const ownDomainsOf = async (bridge) => {
  const env = String(process.env.OUTLOOK_WEB_MCP_OWN_DOMAINS || '').split(/[,;\s]+/).filter(Boolean);
  try { const s = await bridge.request('status', {}, 15000); const d = String(s.account || '').split('@')[1]; if (d) env.push(d); } catch { /* sem conta */ }
  return [...new Set(env.map((d) => d.toLowerCase()))];
};

// Avalia um e-mail (usado por scan_threats e find_bills). b64 opcional (evita baixar o MIME duas vezes).
// qdir: pasta de quarentena deste e-mail (compactados e Defender). Devolve { r, sc, defender }.
export async function assessMessage(bridge, { mailbox, id, received, b64, ownDomains = [], defender: useDefender = false, qdir }) {
  // sem pasta informada (avisos do vigia): usa uma temporária; antes, todo e-mail com compactado falhava na avaliação
  if (!qdir) {
    const tmp = join(DIR, 'quarentena', `tmp-${process.pid}-${Date.now().toString(36)}`);
    try { return await assessMessage(bridge, { mailbox, id, received, b64, ownDomains, defender: useDefender, qdir: tmp }); }
    finally { rmSync(tmp, { recursive: true, force: true }); }
  }
  if (!b64) ({ b64 } = await bridge.request('get_mime', { mailbox, id }, 180000));
  const r = await analyzeMime(Buffer.from(b64, 'base64'), { ownDomains });
  // compactados: olhar dentro
  for (const att of r.attachments) if (ARCHIVE_EXT.has(extname(att.name).toLowerCase())) r.signals.push(...await inspectArchive(att, qdir));
  // zip com senha de remetente autenticado e conhecido (mesma regra de risk.js/relaxEncryptedRisk): vale pouco
  const zp = r.signals.filter((s) => s.code === 'zip_password');
  if (zp.length && r.parsed.from?.address) {
    const from = r.parsed.from.address.toLowerCase(), t = Date.parse(received || r.parsed.date || '');
    const h = await bridge.request('search', { mailbox, folder: 'all', sender: from, has_attachments: true,
      until: Number.isFinite(t) ? new Date(t - 1000).toISOString() : undefined, limit: 1 }, 120000).catch(() => ({ total: 0 }));
    const tr = senderTrust({ header: r.header, headerSignals: r.headerSignals, prior: Number(h.total) || 0, from });
    if (tr.trusted) for (const s of zp) { s.pts = 10; s.msg += ` (remetente conhecido e autenticado: ${tr.prior} e-mails anteriores com anexo)`; }
  }
  // guia de imposto / compra não pedida: quem nunca escreveu antes é suspeito; contador ou fornecedor conhecido e
  // autenticado (3+ e-mails anteriores) quase não pesa
  const charge = r.signals.filter((s) => s.code === 'tax_guide' || s.code === 'tax_gov_imitation' || s.code === 'unsolicited_charge');
  if (charge.length && r.parsed.from?.address) {
    const from = r.parsed.from.address.toLowerCase(), t = Date.parse(received || r.parsed.date || '');
    const h = await bridge.request('search', { mailbox, folder: 'all', sender: from, until: Number.isFinite(t) ? new Date(t - 1000).toISOString() : undefined, limit: 3 }, 120000).catch(() => null);
    const prior = h ? Number(h.total ?? h.items?.length) || 0 : null;
    if (prior === 0) r.signals.push({ pts: 20, code: 'first_contact', msg: 'primeiro e-mail deste remetente para esta caixa (cobrança de quem nunca escreveu)' });
    else if (prior >= PRIOR_MIN && /^(pass|bestguesspass)$/.test(r.header.dmarc || '')) for (const s of charge) { s.pts = Math.min(s.pts, 5); s.msg += ` (remetente conhecido: ${prior}+ e-mails anteriores)`; }
  }
  applyTrustList(r.signals, r.header, r.parsed.from?.address, { forwarded: r.forwarded });   // zip com senha entra depois da análise
  // Defender (opcional): grava os anexos na quarentena e varre
  let defender;
  if (useDefender && r.attachments.length) {
    mkdirSync(qdir, { recursive: true });
    const written = [];
    for (const att of r.attachments) { const f = join(qdir, safeName(att.name, 100)); if (!existsSync(f)) writeFileSync(f, att.buf); written.push(f); }
    await new Promise((ok) => setTimeout(ok, 1500));    // a proteção em tempo real age ao gravar
    const vanished = written.filter((f) => !existsSync(f));
    const d = await defenderScan(qdir);
    defender = d.error ? { error: d.error } : { infected: d.infected || vanished.length > 0, threats: d.threats?.length ? d.threats : undefined,
      removed_by_realtime: vanished.length ? vanished.map((f) => f.split(/[\\/]/).pop()) : undefined };
    if (defender.infected) r.signals.push({ pts: 100, code: 'defender', msg: `Microsoft Defender detectou ameaça${d.threats?.[0] ? `: ${d.threats[0].threat}` : ' (arquivo removido pela proteção em tempo real)'}` });
  }
  return { r, sc: scoreOf(r.signals), defender };
}

export async function scanThreats(bridge, a, report = () => {}) {
  // com ids, verifica todos os ids passados (até 5000); com filtros, padrão 30
  const max = Math.min(a.max_messages || (a.ids?.length ? a.ids.length : 30), 5000);
  // 1) seleção
  let rows = [];
  if (a.ids?.length) rows = [...new Set(a.ids)].slice(0, max).map((id) => ({ id }));
  else {
    const since = a.since || new Date(Date.now() - 7 * 86400000).toISOString().slice(0, 10);
    for (let off = 0; rows.length < max; off += 200) {
      const r = await bridge.request('search', { mailbox: a.mailbox, folder: a.folder || 'inbox', since, until: a.until, sender: a.sender,
        subject: a.subject, is_read: a.is_read, has_attachments: a.has_attachments, limit: Math.min(200, max - rows.length), offset: off }, 180000);
      rows.push(...r.items);
      if (!r.more || !r.items.length) break;
    }
  }
  if (!rows.length) return { scanned: 0, note: 'nenhum e-mail com esses filtros' };
  const ownDomains = await ownDomainsOf(bridge);
  const qroot = join(DIR, 'quarentena', `${stamp()}`);
  const results = [], errors = [], unsolicited = [];
  let dCount = 0;
  for (let i = 0; i < rows.length; i++) {
    report(i, rows.length);
    const row = rows[i];
    try {
      const qdir = join(qroot, String(row.id).slice(-10).replace(/[^A-Za-z0-9]/g, '') || String(i));
      const { r, sc, defender } = await assessMessage(bridge, { mailbox: a.mailbox, id: row.id, received: row.received, ownDomains, defender: a.defender, qdir });
      if (defender) dCount++;
      if (r.signals.some((s) => UNSOLICITED.has(s.code))) unsolicited.push(row.id);
      const p = r.parsed;
      results.push({
        id: row.id, received: row.received || p.date, from: row.from || (p.from ? `${p.from.name || ''} <${p.from.address}>`.trim() : null),
        subject: row.subject ?? p.subject, folder: row.folder, score: sc.score, level: sc.level,
        reasons: r.signals.sort((x, y) => y.pts - x.pts).slice(0, 8).map((s) => s.msg),
        auth: [r.header.spf && `spf=${r.header.spf}`, r.header.dkim && `dkim=${r.header.dkim}`, r.header.dmarc && `dmarc=${r.header.dmarc}`].filter(Boolean).join(' ') || undefined,
        microsoft: r.header.scl != null || r.header.cat ? `SCL ${r.header.scl ?? '-'}${r.header.cat ? ` CAT:${r.header.cat}` : ''}${r.header.bcl != null ? ` BCL ${r.header.bcl}` : ''}` : undefined,
        links_suspeitos: r.links.links.length ? r.links.links : undefined,
        anexos: r.attachments.filter((x) => !x.inline || x.signals.length).map((x) => ({ name: x.name, bytes: x.bytes,
          risco: x.signals.length ? x.signals.map((s) => s.msg).join('; ') : undefined })),
        defender,
      });
    } catch (e) { errors.push({ id: row.id, subject: row.subject, error: e.message }); }
  }
  // a quarentena só fica se o Defender foi usado (para conferência); senão apaga
  if (!a.defender) rmSync(qroot, { recursive: true, force: true });
  results.sort((x, y) => y.score - x.score);
  const n = (lv) => results.filter((r) => r.level === lv).length;
  const risky = results.filter((r) => r.level !== 'baixo');
  return {
    scanned: results.length, own_domains: ownDomains, alto: n('alto'), medio: n('médio'), baixo: n('baixo'),
    defender: a.defender ? { scanned_messages: dCount, quarantine_dir: qroot } : undefined,
    results: a.only_risky === false ? results : risky,
    clean_hidden: a.only_risky === false ? undefined : results.length - risky.length || undefined,
    errors: errors.length ? errors.slice(0, 10) : undefined,
    next: risky.length ? 'Mostre ao usuário. Com o OK dele, mova os de risco para o lixo eletrônico com outlook_update_messages {ids, action:{move_to:"junkemail"}} (reversível com outlook_undo). Não abra anexos nem links desses e-mails.' : undefined,
    verificar_cobranca: unsolicitedHint(unsolicited, a.mailbox),
  };
}

// Cobrança possivelmente não solicitada (oferta disfarçada de boleto, "finalize o pedido", primeiro contato cobrando):
// as análises apontam a verificação completa em vez de deixar a recomendação de pagar para o julgamento do momento.
export const UNSOLICITED = new Set(['proposal_boleto', 'unsolicited_charge', 'first_contact']);
export function unsolicitedHint(ids = [], mailbox) {
  if (!ids.length) return undefined;
  return { ids: [...new Set(ids)].slice(0, 20), mailbox: mailbox || undefined,
    acao: 'Cobrança possivelmente não solicitada: antes de recomendar pagamento, rode outlook_verify_charge {id, mailbox} em cada uma e siga a skill verificar-cobranca (pesquisa pública do fornecedor, veredito, ações só com OK do usuário).' };
}
