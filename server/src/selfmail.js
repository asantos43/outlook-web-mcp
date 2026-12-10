import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { threadRows } from './threads.js';
import { conversationsToPdf } from './pdf.js';
import { isHandle, fromHandle } from './handles.js';
// Texto simples -> HTML do e-mail que o usuário manda para si mesmo (outlook_send_to_me). Quem escreve é um agente que
// leu e-mails de terceiros, então nada de HTML, imagens nem links: um e-mail malicioso não consegue usar o relatório
// para vazar dados (ex.: imagem remota com informações no endereço). Aceita só títulos, listas, tabelas e negrito.
const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const noLinks = (s) => s.replace(/\b(?:https?|ftp|file):\/\/\S+|\bwww\.\S+/gi, '(link removido)');
const inline = (s) => esc(noLinks(s)).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
const cells = (l) => l.trim().replace(/^\||\|$/g, '').split('|').map((c) => c.trim());
const CELL = 'style="border:1px solid #d0d5dd;padding:6px 9px;text-align:left;vertical-align:top"';

export function reportHtml(text) {
  const lines = String(text || '').replace(/\r/g, '').split('\n');
  const out = [];
  let list = false;
  const endList = () => { if (list) { out.push('</ul>'); list = false; } };
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    let m;
    if (/^\s*\|.*\|\s*$/.test(l)) {
      endList();
      const rows = [];
      while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) rows.push(lines[i++]);
      i--;
      const body = rows.filter((r) => !/^[\s|:-]+$/.test(r));
      const head = rows.length > 1 && /^[\s|:-]+$/.test(rows[1]);
      out.push('<table style="border-collapse:collapse;margin:6px 0">' + body.map((r, n) => {
        const tag = head && n === 0 ? 'th' : 'td';
        return `<tr>${cells(r).map((c) => `<${tag} ${CELL}>${inline(c)}</${tag}>`).join('')}</tr>`;
      }).join('') + '</table>');
    } else if ((m = /^(#{1,3})\s+(.*)$/.exec(l))) {
      endList();
      const size = [19, 16, 14][m[1].length - 1];
      out.push(`<div style="font-size:${size}px;font-weight:bold;margin:16px 0 6px">${inline(m[2])}</div>`);
    } else if ((m = /^\s*[-*]\s+(.*)$/.exec(l))) {
      if (!list) { out.push('<ul style="margin:4px 0">'); list = true; }
      out.push(`<li style="margin:3px 0">${inline(m[1])}</li>`);
    } else {
      endList();
      if (l.trim()) out.push(`<div style="margin:4px 0">${inline(l)}</div>`);
    }
  }
  endList();
  return `<div style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1d2129">${out.join('')}</div>`;
}

const ADDRESS = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/;
export const MAX_REPORT_RECIPIENTS = 25;

// "a@x.com, b@y.com; lista@z.com" -> { list: ['a@x.com', ...] } ou { error }. Só endereços simples, separados por vírgula,
// ponto e vírgula ou espaço: nada de "Nome <a@b>". Uma lista de distribuição ou um grupo do Outlook é um endereço só.
export function parseRecipients(text) {
  const list = [];
  for (const raw of String(text || '').split(/[\s,;]+/)) {
    if (!raw) continue;
    if (!ADDRESS.test(raw)) return { error: `não é um endereço de e-mail: ${raw.slice(0, 80)}` };
    const a = raw.toLowerCase();
    if (!list.includes(a)) list.push(a);
  }
  if (list.length > MAX_REPORT_RECIPIENTS) return { error: `no máximo ${MAX_REPORT_RECIPIENTS} endereços (use uma lista de distribuição)` };
  return { list };
}

// Destinos do relatório: a própria conta, ou os endereços que o USUÁRIO fixou ao registrar a rotina (variável de ambiente
// do servidor). Nunca vêm do agente.
export function reportRecipients(account) {
  const v = (process.env.OUTLOOK_WEB_MCP_REPORT_TO || '').trim();
  if (!v) return [account.toLowerCase()];
  const r = parseRecipients(v);
  if (r.error || !r.list.length) throw new Error(`OUTLOOK_WEB_MCP_REPORT_TO: ${r.error || 'vazio'}: nada foi enviado`);
  return r.list;
}

const MAX_PDF = 20 * 1024 * 1024;

// O agente só diz QUAIS conversas; quem monta o PDF é o servidor (não há como anexar um arquivo qualquer).
export async function conversationsAttachment(bridge, ids, title) {
  const dir = mkdtempSync(join(tmpdir(), 'owmcp-resumo-'));
  try {
    const convs = [], seen = new Set(), failed = [];
    for (const v of ids) {
      try {
        const h = isHandle(v) ? fromHandle(v) : { id: v };
        const { rows } = await threadRows(bridge, { mailbox: h.mailbox, id: h.id, max: 30 });
        const bufs = [];
        for (const row of rows) {
          const key = row.message_id || row.id;
          if (seen.has(key)) continue;
          seen.add(key);
          const mime = await bridge.request('get_mime', { mailbox: h.mailbox, id: row.id }, 180000);
          bufs.push(Buffer.from(mime.b64, 'base64'));
        }
        if (bufs.length) convs.push(bufs);
      } catch (e) { failed.push(`${v}: ${e.message}`.slice(0, 200)); }
    }
    if (!convs.length) throw new Error(failed[0] || 'nenhuma conversa encontrada');
    const out = join(dir, 'conversas.pdf');
    const r = await conversationsToPdf(convs, { output: out, title });
    const body = readFileSync(out);
    if (body.length > MAX_PDF) throw new Error('o PDF passou de 20 MB: escolha menos conversas');
    return { body, info: { conversas: r.conversas, mensagens: r.mensagens, kb: r.kb, fora_do_pdf: failed.length ? failed : undefined } };
  } catch (e) {
    throw new Error(`o PDF das conversas não foi gerado (${e.message}). Nada foi enviado.`);
  } finally { try { rmSync(dir, { recursive: true, force: true }); } catch { /* arquivo em uso */ } }
}
