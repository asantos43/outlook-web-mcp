// Autoteste: o MCP usa as chamadas internas do Outlook Web, que a Microsoft pode mudar sem avisar. Aqui cada função é
// exercitada e conferida, para saber qual quebrou antes de precisar dela.
import PostalMime from 'postal-mime';
import { isoLocal } from './calendar.js';
import { buildMime } from './compose.js';

const need = (cond, what) => { if (!cond) throw new Error(`resposta sem ${what}`); };

export async function selfTest(bridge, { escrita = false } = {}) {
  const items = [];
  const check = async (funcao, fn) => {
    const t0 = Date.now();
    try { const detalhe = await fn(); items.push({ funcao, ok: true, detalhe, ms: Date.now() - t0 }); return true; }
    catch (e) { items.push({ funcao, ok: false, erro: /comando desconhecido/.test(e.message) ? 'a extensão é antiga: recarregue-a' : e.message.slice(0, 250), ms: Date.now() - t0 }); return false; }
  };
  let account;
  if (!(await check('conexão com o Outlook', async () => { account = (await bridge.request('status', {}, 15000)).account; need(account, 'conta'); }))) {
    return { ok: false, sem_conexao: true, itens: items };
  }
  let groups = [], first = null;
  await check('lista de grupos', async () => { const r = await bridge.request('list_mailboxes', {}, 60000); if (r.groups_error) throw new Error(r.groups_error); groups = r.groups || []; return `${groups.length} grupos`; });
  await check('pastas', async () => { const r = await bridge.request('list_folders', {}, 60000); need(r.folders?.some((f) => f.well_known === 'inbox' || /inbox|entrada/i.test(f.path)), 'a Caixa de Entrada'); });
  await check('busca', async () => {
    const r = await bridge.request('search', { folder: 'inbox', limit: 3 }, 60000);
    first = r.items?.[0] || null;
    need(Array.isArray(r.items) && (!first || (first.id && first.received)), 'id e data');
    return first ? undefined : 'caixa vazia: leitura não testada';
  });
  if (first) {
    await check('leitura de e-mail', async () => { const m = await bridge.request('get_message', { id: first.id, max_chars: 500 }, 60000); need(m.id && typeof m.body === 'string', 'corpo'); });
    await check('e-mail original (.eml, usado no backup)', async () => {
      const p = await PostalMime.parse(Buffer.from((await bridge.request('get_mime', { id: first.id }, 180000)).b64, 'base64'), { attachmentEncoding: 'base64' });
      need(p.from || p.subject, 'cabeçalhos');
    });
    await check('estado dos e-mails (organizar e desfazer)', async () => { const [s] = await bridge.request('get_state', { ids: [first.id] }, 60000); need(s?.folder_id, 'a pasta'); });
  }
  if (groups[0]) await check('leitura de grupo', async () => { need(Array.isArray((await bridge.request('search', { mailbox: groups[0].address, limit: 1 }, 60000)).items), 'itens'); });
  await check('agenda', async () => {
    const now = new Date();
    await bridge.request('calendar_view', { start: isoLocal(now), end: isoLocal(new Date(now.getTime() + 7 * 86400000)), max: 5 }, 120000);
  });
  await check('busca de contatos', async () => { need(Array.isArray((await bridge.request('find_people', { query: account.split('@')[0].slice(0, 4), limit: 3 }, 60000)).people), 'lista'); });

  if (escrita) {
    // um rascunho de teste: criado, editado, com anexo, e levado para Itens Excluídos. Nada é enviado.
    let draft = null;
    await check('criar rascunho', async () => {
      const mime = buildMime({ to: [{ address: account }], subject: 'Autoteste do Outlook Web MCP', text: 'Rascunho de teste.' });
      draft = (await bridge.request('create_draft_mime', { b64: mime.toString('base64') }, 120000)).id;
      need(draft, 'id');
    });
    if (draft) {
      const read = () => bridge.request('get_message', { id: draft, max_chars: 500 }, 60000);
      await check('editar rascunho', async () => {
        await bridge.request('update_draft', { id: draft, change_key: (await read()).change_key, subject: 'Autoteste (editado)' }, 60000);
        need(/editado/.test((await read()).subject), 'o assunto novo');
      });
      await check('anexar e tirar anexo', async () => {
        await bridge.request('add_attachments', { id: draft, files: [{ name: 'teste.txt', type: 'text/plain', b64: Buffer.from('teste').toString('base64') }] }, 60000);
        const att = (await read()).attachments?.find((x) => x.name === 'teste.txt');
        need(att, 'o anexo');
        await bridge.request('delete_attachments', { ids: [att.id] }, 60000);
      });
      await check('mover e-mail (rascunho de teste para Itens Excluídos)', async () => {
        const r = await bridge.request('move_items', { ids: [draft], to: 'deleteditems' }, 60000);
        need(r?.results?.length && !r.results[0].error, 'confirmação');
      });
    }
  }
  const failed = items.filter((x) => !x.ok);
  return { ok: !failed.length, falhas: failed.length || undefined, itens: items,
    nao_testado: ['envio', 'restauração', 'escrita na agenda', ...(escrita ? [] : ['rascunhos e mover (use escrita=true)'])] };
}

// Uma vez por dia, só leitura; avisa quando o conjunto do que falha muda.
export async function scheduledSelfTest(bridge, state, notify, now = Date.now()) {
  if (now - (state.at || 0) < 86400000) return null;
  const r = await selfTest(bridge);
  if (r.sem_conexao) return null;   // navegador fechado: o vigia já avisa; tenta de novo depois
  state.at = now;
  const failed = r.itens.filter((x) => !x.ok).map((x) => x.funcao).join(', ');
  if (failed !== (state.failed || '')) {
    if (failed) notify({ titulo: 'Autoteste: funções do Outlook falhando', linhas: [`Falharam: ${failed}.`, 'Provável mudança no Outlook Web (ou, no modo extensão, extensão desatualizada). Detalhes: outlook_selftest.'] });
    else notify({ titulo: 'Autoteste: tudo voltou a funcionar', linhas: [] });
  }
  state.failed = failed;
  return r;
}
