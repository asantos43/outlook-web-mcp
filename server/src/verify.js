// Verificação de cobrança (outlook_verify_charge): a parte mecânica da skill verificar-cobranca, em código, para sair
// sempre igual. Junta os e-mails do fornecedor, a autenticação, os sinais de oferta não solicitada, se a empresa já
// respondeu ou tem fornecedor habitual do mesmo serviço, e propõe um veredito. A pesquisa pública do fornecedor e a
// decisão final ficam com o agente (skill) e o usuário. Só leitura.
import { explainMessage } from './analyze.js';
import { ownDomainsOf } from './scan.js';
import { PROPOSAL } from './risk.js';
import { corpusQuery } from './corpus.js';
import { BULK, BILL } from './threads.js';
import { stripQuotes } from './quotes.js';

const addrOf = (from) => (String(from || '').match(/<([^>]+)>/)?.[1] || String(from || '')).trim().toLowerCase();
const nameOf = (from) => String(from || '').replace(/<[^>]*>/, '').replace(/["']/g, '').trim();
const domOf = (a) => addrOf(a).split('@')[1] || '';
const day = (s) => String(s || '').slice(0, 10);

// Plataformas de cobrança/envio: o domínio é da plataforma, não do fornecedor (qualquer empresa se cadastra nelas).
export const PLATFORM = /(^|\.)(asaas\.com|iugu\.com|pagar\.me|vindi\.com\.br|mercadopago\.com(\.br)?|pagseguro\.(uol\.)?com\.br|pagbank\.com\.br|nibo\.com\.br|contaazul\.com|efipay\.com\.br|gerencianet\.com\.br|cobrefacil\.com\.br|boletobancario\.com|stripe\.com|paypal\.com|sendgrid\.net|mailgun\.org|amazonses\.com)$/i;

// Serviços que costumam ser vendidos com "renovação" ou "boleto-proposta". Usado para procurar o fornecedor habitual.
export const SERVICES = [
  ['certificado digital', /certificad[oa]s? digita(l|is)|e-?cnpj|e-?cpf|\bICP-Brasil\b/i],
  ['registro de domínio', /registro (de |do )?dom[íi]nio|renova[çc][ãa]o (de |do )?dom[íi]nio/i],
  ['registro de marca', /registro (de |da )?marca|\bINPI\b/i],
  ['cadastro em guia/lista de empresas', /guia (comercial|de empresas)|lista (telef[ôo]nica|de empresas)|cadastro nacional de empresas/i],
  ['anuidade/assinatura', /anuidade|assinatura anual|plano anual|renova[çc][ãa]o (da |de )?(assinatura|licen[çc]a)/i],
];

// Sinais de oferta não solicitada no texto (puro, sem rede).
export function unsolicitedSignals(text, from = '') {
  const t = String(text || ''), out = [];
  const add = (code, msg) => out.push({ code, msg });
  if (PROPOSAL.test(t)) add('boleto_proposta', 'o texto diz que é uma proposta: pagar significa aceitar a oferta; sem pagamento, nada acontece');
  if (/(finalize|conclua|complete)\w* (o |a |seu |sua )?(pagamento|pedido|compra|emiss[ãa]o)|s[óo] falta (um|mais um) passo|recebemos (o |seu )?pedido/i.test(t))
    add('conclua_pedido', 'pede para "finalizar" um pedido ou compra');
  if (/\burgente\b|restam (menos de )?\d+ ?(h|horas|minutos|dias)|[úu]ltim[oa]s? (horas|chance|dia)|vence hoje|ser[áa] (bloquead|suspens|cancelad)/i.test(t))
    add('urgencia', 'pressão de prazo ou ameaça (urgente, restam N horas, vai ser bloqueado)');
  if (/(como|conforme) (j[áa] )?(falamos|conversamos|combinamos)|est[aá]va(mos)? falando (ontem |hoje )?(sobre|com) voc[eê]s?|conforme (nossa )?conversa/i.test(t))
    add('falsa_intimidade', 'cita uma conversa anterior ("como falamos") que não aparece nos e-mails');
  if (/(seu|sua|o|a) [\wÀ-ú ]{0,40}(vai expirar|est[áa] (pr[óo]xim[oa]|perto) d[oa] vencimento|vence em breve|est[áa] vencendo)/i.test(t) && !/\b\d{2}\/\d{2}\/\d{4}\b/.test(t))
    add('vencimento_generico', 'diz que algo vai vencer sem dizer o quê nem quando');
  const local = addrOf(from).split('@')[0] || '';
  if (/[a-z]\d{3,}$/i.test(local) || /\+\d{3,}$/.test(local)) add('remetente_em_massa', `remetente numerado (${local}@…), típico de envio em massa`);
  if (BULK.test(t)) add('descadastro', 'tem link de descadastro (e-mail de marketing)');
  return out;
}

// Sinal de que o serviço foi de fato prestado por aquele remetente (não só oferecido).
export const ISSUED = /(foi |est[áa] )?(emitid[oa]|aprovad[oa]|renovad[oa]|instalad[oa]|ativad[oa])|pronto para (uso|instala)|v[áa]lido at[ée]|validade/i;

// O domínio é do próprio fornecedor (ex. a loja que cobra por uma plataforma e manda propaganda do seu domínio)?
// Compara a primeira palavra marcante do nome exibido com o domínio (ignora termos genéricos de razão social).
const GENERIC = /^(ltda|eireli|me|epp|sa|s\/a|tecnologia|servicos|servi[çc]os|solucoes|solu[çc][õo]es|digital|comercio|com[ée]rcio|brasil|do|da|de|e|the|inc|llc|group|grupo)$/i;
export function sameSupplier(domain, display = '', subject = '') {
  const d = String(domain || '').toLowerCase().replace(/\.(com|net|org)(\.br)?$|\.br$/, '');
  const tokens = String(display || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').split(/[^a-z0-9]+/).filter((w) => w.length >= 3 && !GENERIC.test(w));
  return tokens.length > 0 && d.replace(/[^a-z0-9]/g, '').includes(tokens[0]);
}

export function serviceOf(text, given) {
  if (given) return { nome: given, re: new RegExp(given.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i') };
  for (const [nome, re] of SERVICES) if (re.test(text)) return { nome, re };
  return null;
}

// Veredito a partir das evidências (puro, testável).
export function verdictOf({ risco = {}, sinais = [], relacao = {}, historico = {} }) {
  const has = (c) => sinais.some((s) => s.code === c);
  const why = [];
  if ((risco.score ?? 0) >= 60) {
    why.push(`risco alto (${risco.score}) nas verificações de segurança`);
    return { veredito: 'golpe', certeza: 'alta', motivos: why };
  }
  const offer = has('boleto_proposta');
  const pushy = ['conclua_pedido', 'urgencia', 'falsa_intimidade', 'vencimento_generico', 'remetente_em_massa'].filter(has);
  const related = relacao.respondemos || relacao.fornecedor_habitual_e_este;
  if (offer) why.push('boleto-proposta: é oferta, não dívida');
  if (pushy.length) why.push(`táticas de venda: ${pushy.join(', ')}`);
  if (!relacao.respondemos) why.push('ninguém da empresa respondeu a este fornecedor nos e-mails');
  const emitiu = (relacao.outros_fornecedores || []).filter((f) => f.emissao);
  if (emitiu.length) why.push(`outro fornecedor já emitiu/renovou o serviço para a empresa: ${emitiu.map((f) => f.dominio).join(', ')}`);
  else if (relacao.outros_fornecedores?.length) why.push(`outros remetentes falam do mesmo serviço (sem sinal de emissão): ${relacao.outros_fornecedores.map((f) => f.dominio).join(', ')}`);
  if (historico.so_cobrancas) why.push('todo o histórico do remetente é de cobranças/lembretes');
  if (offer && !related) return { veredito: 'oferta_nao_solicitada', certeza: 'alta', motivos: why };
  if ((pushy.length >= 2 || (pushy.length && historico.so_cobrancas)) && !related) return { veredito: 'oferta_nao_solicitada', certeza: 'média', motivos: why };
  if (related && !offer && !pushy.length) {
    return { veredito: 'provavelmente_devida', certeza: relacao.respondemos ? 'média' : 'baixa',
      motivos: ['há relação com o fornecedor (resposta nossa ou serviço habitual)', ...why.filter((w) => !/ninguém/.test(w))] };
  }
  return { veredito: 'indeterminado', certeza: 'baixa', motivos: why.length ? why : ['poucos sinais nos e-mails'] };
}

export async function verifyCharge(bridge, a) {
  const { id, mailbox } = a;
  const ex = await explainMessage(bridge, { mailbox, id });
  const [b] = await bridge.request('get_bodies', { mailbox, ids: [id], max_chars: 50000 }).catch(() => []);
  const body = stripQuotes(b?.body || '').text;
  const from = ex.email.de || '', sender = addrOf(from), dom = domOf(from), display = nameOf(from);
  const platform = PLATFORM.test(dom);
  const own = await ownDomainsOf(bridge);
  const isOwn = (f) => own.some((d) => domOf(f).endsWith(d));
  const since = a.since || new Date(Date.now() - 730 * 864e5).toISOString().slice(0, 10);
  const boxes = [...new Set([mailbox || null, ...(a.mailboxes || [])])];

  // 1) histórico do remetente (e, fora de plataforma, do domínio todo) nas caixas pedidas
  const seen = new Map();
  const keep = (r, mb) => { const k = r.message_id || `${r.subject}|${r.received}`; if (!seen.has(k)) seen.set(k, { ...r, _mb: mb }); };
  // "all" não inclui o Lixo Eletrônico, para onde ofertas costumam ser movidas: busca nele também
  for (const mb of boxes) {
    for (const s of [sender, platform ? null : dom, platform && display ? display : null].filter(Boolean)) {
      for (const folder of ['all', 'junkemail']) {
        const r = await bridge.request('search', { mailbox: mb, folder, sender: s, since, limit: 100 }, 120000).catch(() => ({ items: [] }));
        for (const it of r.items || []) if (platform ? (addrOf(it.from) === sender || nameOf(it.from) === display) : true) keep(it, mb);
      }
    }
  }
  const hist = [...seen.values()].sort((x, y) => String(x.received).localeCompare(String(y.received)));
  const doFornecedor = hist.filter((m) => !isOwn(m.from));
  const internos = hist.filter((m) => isOwn(m.from));
  const cobr = doFornecedor.filter((m) => BILL.test(`${m.subject} ${m.preview || ''}`) || /pagamento|vencimento|boleto/i.test(`${m.subject} ${m.preview || ''}`));

  // 2) respondemos? Itens Enviados da caixa do usuário com o assunto das conversas do fornecedor e o fornecedor como destino
  const subjects = [...new Set(doFornecedor.map((m) => String(m.subject || '').replace(/^((re|res|enc|fw|fwd|tr)\s*:\s*)+/i, '').trim()).filter(Boolean))].slice(0, 6);
  const respostas = [];
  for (const s of subjects) {
    const r = await bridge.request('search', { folder: 'sentitems', subject: s.slice(0, 80), since, limit: 20 }, 120000).catch(() => ({ items: [] }));
    for (const it of r.items || []) if (String(it.to || '').toLowerCase().includes(platform ? sender : dom) || (platform && display && String(it.to || '').includes(display))) respostas.push(it);
  }
  // respostas guardadas no corpus de grupos (mensagem de domínio próprio para o fornecedor)
  const raw = corpusQuery({ mailbox: 'all', since, _raw: true });
  const rows = Array.isArray(raw) ? raw : [];
  for (const r of rows) if (isOwn(r.from) && String(r.to || '').toLowerCase().includes(platform ? sender : dom)) respostas.push(r);

  // 3) fornecedor habitual do mesmo serviço (outros remetentes falando do serviço, no corpus de todas as caixas)
  const svc = serviceOf(`${ex.email.assunto || ''}\n${body}`, a.service);
  let outros = [];
  const mesmo = [];
  if (svc) {
    const g = new Map();
    for (const r of rows) {
      const d = domOf(r.from);
      if (!d || d === dom || isOwn(r.from) || PLATFORM.test(d)) continue;
      const txt = `${r.subject || ''}\n${r.preview || ''}`;
      if (!svc.re.test(txt)) continue;
      const e = g.get(d) || { dominio: d, n: 0, primeiro: r.received, ultimo: r.received, exemplo: r.subject, emissao: false };
      e.n++; if (r.received < e.primeiro) e.primeiro = r.received; if (r.received > e.ultimo) e.ultimo = r.received;
      if (ISSUED.test(txt)) { e.emissao = true; e.exemplo = r.subject; }
      g.set(d, e);
    }
    const fmt = (e) => ({ ...e, primeiro: day(e.primeiro), ultimo: day(e.ultimo), emissao: e.emissao || undefined });
    for (const e of g.values()) if (sameSupplier(e.dominio, display, ex.email.assunto)) mesmo.push(fmt(e));
    // quem emitiu/renovou/aprovou o serviço vem antes de quem só fala dele
    outros = [...g.values()].filter((e) => !sameSupplier(e.dominio, display, ex.email.assunto))
      .sort((x, y) => (y.emissao - x.emissao) || (y.n - x.n)).slice(0, 5).map(fmt);
  }

  const sinais = unsolicitedSignals(`${ex.email.assunto || ''}\n${body}`, from);
  const historico = { emails: hist.length, do_fornecedor: doFornecedor.length, cobrancas: cobr.length, encaminhamentos_internos: internos.length,
    primeiro: day(hist[0]?.received), ultimo: day(hist.at(-1)?.received), so_cobrancas: doFornecedor.length > 0 && cobr.length === doFornecedor.length };
  const relacao = { respondemos: respostas.length > 0, respostas: respostas.slice(0, 5).map((r) => ({ data: day(r.received), assunto: r.subject, para: r.to })),
    servico: svc?.nome, outros_fornecedores: outros, mesmo_fornecedor_outro_dominio: mesmo.length ? mesmo : undefined,
    fornecedor_habitual_e_este: false };
  const v = verdictOf({ risco: { score: ex.risco?.score }, sinais, relacao, historico });
  // ações só com e-mails da caixa analisada (os apelidos #n guardam a caixa da chamada)
  const ids = doFornecedor.filter((m) => m._mb === (mailbox || null)).map((m) => m.id);

  return {
    email: { id, mailbox: mailbox || undefined, assunto: ex.email.assunto, de: from, data: day(ex.email.data) },
    fornecedor: { remetente: sender, dominio: dom, plataforma_de_cobranca: platform ? dom : undefined, nome_exibido: display || undefined,
      cnpjs: ex.conteudo?.cnpjs, valores: ex.conteudo?.valores, vencimentos: ex.conteudo?.vencimentos },
    autenticacao: ex.risco?.autenticacao, risco: ex.risco?.score != null ? { score: ex.risco.score, nivel: ex.risco.nivel, sinais: ex.risco.sinais?.slice(0, 6) } : ex.risco,
    sinais_de_oferta: sinais.length ? sinais.map((s) => `${s.code}: ${s.msg}`) : undefined,
    historico: { ...historico, linha_do_tempo: hist.slice(-15).map((m) => `${day(m.received)} | ${isOwn(m.from) ? 'interno' : 'fornecedor'} | ${m.subject}`) },
    relacao,
    veredito_proposto: v,
    falta: [
      'Pesquisa pública do fornecedor (razão social e CNPJ do fornecedor, nunca dados da empresa do usuário): existência, reclamações, credenciamento que alega.',
      relacao.servico && !outros.length ? `Nenhum outro fornecedor de "${relacao.servico}" no corpus: diga o período coberto e sugira confirmar com quem cuida do serviço.` : undefined,
    ].filter(Boolean),
    acoes_possiveis: ids.length ? {
      marcar_ignorar: { tool: 'outlook_mark', items: ids, status: 'ignorar' },
      lixo_eletronico: { tool: 'outlook_update_messages', ids, mailbox: mailbox || undefined, action: { move_to: 'junkemail' } },
      aviso: 'Só com o OK explícito do usuário. Bloquear: o remetente específico, nunca o domínio inteiro de uma plataforma de cobrança.',
    } : undefined,
    next: 'Siga a skill verificar-cobranca: faça a pesquisa pública do fornecedor, apresente o veredito com as evidências e ofereça as ações (com OK).',
  };
}
