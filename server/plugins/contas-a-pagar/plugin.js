// Fatos do plugin de contas a pagar. "boleto": o que há de boleto nos anexos e no corpo; "cobranca": o que o assunto e a
// prévia dizem. As regras que usam esses fatos estão em plugin.json.
import { boletosOfMessage, isNewsletter } from '../../src/analyze.js';
import { BILL } from '../../src/threads.js';
import { markOf, readMarks } from '../../src/registry.js';

// honorários/mensalidade/anuidade: cobrança de prestador cujo assunto não diz "fatura" nem "boleto" (o boleto vai no anexo)
const FEE = /\b(honor[áa]rios?|mensalidades?|anuidades?)\b/i;
const PAID = /(payment (has been )?(processed|received)|pagamento (confirmado|recebido|efetuado|realizado|aprovado)|recibo de pagamento|payment receipt|\bpaid\b)/i;
const CLOSED = /^(pago|paga|ignorar|ignorado|cancelado|quitado)$/i;

const textOf = (m) => `${m.subject} ${m.preview}`;
export const billInSubject = (m) => BILL.test(m.subject || '') || FEE.test(m.subject || '');
export const isBill = (m) => (BILL.test(textOf(m)) || FEE.test(textOf(m))) && !PAID.test(textOf(m));
const money = (v) => Number(v).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
export const boletoText = (b) => [b.valor ? money(b.valor) : 'valor não informado', b.vencimento ? `vence ${String(b.vencimento).split('-').reverse().join('/')}` : null].filter(Boolean).join(', ');

export const fatos = {
  boleto: async (ctx) => {
    const m = ctx.item;
    if (!m.has_attachments || PAID.test(textOf(m))) return {};
    let found = [];
    // anexo ilegível não pode calar o aviso: as palavras do assunto continuam valendo
    try { found = await (ctx.servicos.boletos || boletosOfMessage)(ctx.ponte, { mailbox: ctx.mailbox, id: m.id }); }
    catch (e) { ctx.falha(new Error(`anexos não lidos: ${e.message}`)); }
    if (!found?.length) return {};
    const marks = readMarks();
    const closed = (b) => CLOSED.test(markOf(marks, { linha: b.linha, codigo_barras: b.codigo_barras })?.status || '');
    return {
      linha: found[0].linha || found[0].codigo_barras || 'sem linha',
      valor: found[0].valor, vencimento: found[0].vencimento,
      encerrado: found.every(closed),                       // todos já marcados como pagos/ignorados
      resumo: `Boleto${found.length > 1 ? 's' : ''}: ${found.slice(0, 3).map(boletoText).join(' · ')}`,
      lista: found.slice(0, 3).map(({ valor, vencimento }) => ({ valor, vencimento })),
    };
  },
  cobranca: (ctx) => ({
    no_assunto: billInSubject(ctx.item),
    no_texto: isBill(ctx.item),
    confirmacao_de_pagamento: PAID.test(textOf(ctx.item)),
    // só calculado quando a palavra de cobrança está apenas no texto: comunicado com rodapé de descadastro, sem valor nem data
    comunicado: async () => {
      try { return await (ctx.servicos.comunicado || isNewsletter)(ctx.ponte, { mailbox: ctx.mailbox, id: ctx.item.id }); }
      catch (e) { ctx.falha(new Error(`corpo não lido: ${e.message}`)); return false; }
    },
  }),
};

export const validadores = {
  // compara com os boletos anteriores do mesmo remetente (precisa de pelo menos dois); lembrete do mesmo boleto não conta
  async valorForaDoPadrao(ctx) {
    const de = String(await ctx.fato('email.de') || '').toLowerCase();
    const valor = await ctx.fato('boleto.valor');
    const linha = await ctx.fato('boleto.linha');
    const antes = (ctx.memoria.ler(de) || []).filter((x) => x.linha !== linha);
    ctx.memoria.gravar(de, [...antes, { linha, valor }].slice(-12));
    if (antes.length < 2) return null;
    const media = antes.reduce((a, x) => a + x.valor, 0) / antes.length;
    const pct = Math.round((valor / media - 1) * 100);
    if (pct <= (ctx.parametros.acima_do_habitual_pct ?? 30)) return null;
    return { titulo: `Valor ${pct}% acima do habitual deste remetente (média de ${money(media)} em ${antes.length} boletos)` };
  },
};
