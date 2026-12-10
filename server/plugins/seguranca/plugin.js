// Fato "risco": a mesma avaliação de outlook_scan_threats (autenticação, links, anexos, sinais de golpe).
import { assessMessage } from '../../src/scan.js';

export const fatos = {
  risco: async (ctx) => {
    const m = ctx.item;
    const a = await (ctx.servicos.avaliar || assessMessage)(ctx.ponte, { mailbox: ctx.mailbox, id: m.id, received: m.received,
      ownDomains: ctx.usuario.dominio ? [ctx.usuario.dominio] : [] });   // para pegar imitação do próprio domínio
    const motivos = a.r.signals.slice().sort((x, y) => y.pts - x.pts).slice(0, 3).map((s) => s.msg);
    return { nota: a.sc.score, nivel: a.sc.level, motivos, resumo: `Risco: ${a.sc.score} (${a.sc.level}) — ${motivos.join('; ')}`,
      dados: { score: a.sc.score, level: a.sc.level, motivos } };
  },
};
