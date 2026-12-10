// Achar o endereço de alguém pelo nome: diretório e contatos do Outlook; sem resultado, quem já escreveu para o usuário.
const domainOf = (s) => String(s || '').split('@')[1]?.toLowerCase() || '';

// Quem já escreveu: primeiro na caixa do usuário; sem nada, nos grupos (muitos contatos de fora só escrevem para um grupo).
async function fromHistory(bridge, query) {
  const seen = new Map();
  const add = (items, mailbox) => {
    for (const it of items || []) {
      const m = /^(.*?)\s*<([^>]+@[^>]+)>$/.exec(it.from || '');
      const email = (m ? m[2] : it.from || '').toLowerCase();
      if (!email.includes('@') || email.startsWith('/')) continue;
      const p = seen.get(email) || { nome: m?.[1] || undefined, email, emails_recebidos: 0, ultimo: '', em: [], origem: 'histórico de e-mails' };
      p.emails_recebidos++;
      const day = it.received?.slice(0, 10) || '';
      if (day > p.ultimo) p.ultimo = day;
      if (!p.em.includes(mailbox)) p.em.push(mailbox);
      seen.set(email, p);
    }
  };
  add((await bridge.request('search', { folder: 'all', sender: query, limit: 200 }, 180000)).items, 'sua caixa');
  if (!seen.size) {
    const { groups = [] } = await bridge.request('list_mailboxes', {}, 60000);
    for (let i = 0; i < groups.length; i += 4) {   // poucos por vez, para o Outlook não limitar
      await Promise.all(groups.slice(i, i + 4).map((g) => bridge.request('search', { mailbox: g.address, sender: query, limit: 50 }, 60000)
        .then((r) => add(r.items, g.address), () => { /* grupo sem acesso: segue */ })));
    }
  }
  return [...seen.values()].sort((x, y) => y.emails_recebidos - x.emails_recebidos).map((p) => ({ ...p, ultimo: p.ultimo || undefined }));
}

export async function findPeople(bridge, a) {
  const limit = a.limit || 10;
  const account = (await bridge.request('status', {}, 15000)).account;
  let people = [], aviso;
  try {
    const r = await bridge.request('find_people', { query: a.query, limit }, 60000);
    people = (r.people || []).map((p) => ({ nome: p.name, email: p.email, cargo: p.title, empresa: p.company, departamento: p.department, origem: 'diretório/contatos' }));
  } catch (e) {
    aviso = /comando desconhecido/.test(e.message) ? 'Recarregue a extensão no navegador para buscar no diretório.' : `A busca no diretório falhou (${e.message}).`;
  }
  if (!people.length) people = (await fromHistory(bridge, a.query)).slice(0, limit);
  const mine = domainOf(account);
  return {
    pessoas: people.map((p) => ({ ...p, externo: domainOf(p.email) !== mine || undefined })),
    aviso,
    atencao: people.some((p) => p.origem === 'histórico de e-mails') ? 'O nome do remetente é escolhido por quem envia: confira o endereço com o usuário antes de usar.' : undefined,
  };
}
