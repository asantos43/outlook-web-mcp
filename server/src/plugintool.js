// Ferramenta outlook_plugins: listar, ver, gravar, simular, ligar, desligar e remover plugins de aviso (e ler as instruções de um). É o caminho para
// um agente criar plugins mesmo sem acesso a arquivos. As instruções de como escrever um estão na skill criar-plugin.
import { instructionsOf, readPlugin, removePlugin, runExamples, savePlugin, settingsOf, valueOf, withDraft } from './engine.js';
import { nextTime } from './clock.js';
import { HOW_TO_ACT, loadConfig, saveConfig } from './watch.js';

export const ACOES = ['guia', 'listar', 'ver', 'gravar', 'simular', 'ligar', 'desligar', 'remover', 'instrucoes'];
const MAX_BYTES = 300000;

const describe = (p, cfg, falhas) => {
  const s = settingsOf(p, cfg);
  return { nome: p.nome, ligado: p.regras.length ? s.ligado : false, origem: p.origem, substitui_fabrica: p.substitui_fabrica, descricao: p.descricao,
    regras: p.regras.map((r) => `${r.id} (${r.gatilho.tipo}${r.gatilho.momento ? `:${r.gatilho.momento}` : ''})`),
    parametros: Object.keys(s.parametros).length ? s.parametros : undefined, tem_instrucoes: instructionsOf(p.nome) ? true : undefined, erro: p.erro, ultima_falha: falhas[p.nome] };
};

// ligar/desligar e parâmetros ficam no watch.json (ajustes pessoais); as chaves antigas continuam sendo a fonte onde existem
function setSettings(plugin, { ligado, parametros }) {
  const cfg = loadConfig();
  const own = { ...cfg.plugins?.[plugin.nome] };
  if (ligado !== undefined) {
    if (plugin.compat?.ligado) { cfg[plugin.compat.ligado] = ligado; delete own.ligado; }
    else own.ligado = ligado;
  }
  for (const [k, v] of Object.entries(parametros || {})) {
    const old = plugin.compat?.parametros?.[k];
    if (old) { cfg[old] = v; delete own.parametros?.[k]; }
    else own.parametros = { ...own.parametros, [k]: v };
  }
  if (ligado) own.ligado_em = Date.now();   // os gatilhos por tempo contam a partir daqui
  cfg.plugins = { ...cfg.plugins, [plugin.nome]: own };
  saveConfig(cfg);
}

// quem acompanha compromissos ou conta o tempo precisa anotar como as coisas estão no momento em que é ligado
const startsNow = (r) => r.gatilho.momento === 'mudanca' || r.gatilho.tipo === 'demora';
function nextChecks(plugin, cfg) {
  const { parametros } = settingsOf(plugin, cfg);
  return plugin.regras.filter((r) => r.gatilho.tipo === 'horario' || r.gatilho.tipo === 'ausencia').map((r) => {
    const hora = valueOf(r.gatilho.tipo === 'horario' ? r.gatilho.hora : r.gatilho.ate, parametros);
    const t = nextTime(hora, valueOf(r.gatilho.dias, parametros), Date.now());
    return { regra: r.id, primeira: t ? new Date(t).toLocaleString('pt-BR', { weekday: 'short', day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : undefined };
  });
}

export function pluginActions({ watcher, guide }) {
  const find = async (nome) => {
    if (!nome) throw new Error('informe "nome"');
    const p = (await watcher.lista()).find((x) => x.nome === nome);
    if (!p) throw new Error(`plugin "${nome}" não existe (veja acao=listar)`);
    return p;
  };
  const others = async (nome) => (await watcher.lista()).filter((p) => p.nome !== nome);
  const checkSize = (files) => { if (JSON.stringify(files).length > MAX_BYTES) throw new Error('arquivos grandes demais para um plugin'); };
  const watcherNote = () => (loadConfig().enabled ? undefined : 'Os avisos estão desligados: ligue com outlook_watch enabled=true.');

  return async function run({ acao, nome, arquivos, parametros, dias, caixas }) {
    if (acao === 'guia') return guide();
    if (acao === 'listar') {
      const cfg = loadConfig(), falhas = watcher.falhas();
      return { plugins: (await watcher.lista()).map((p) => describe(p, cfg, falhas)), avisos_ligados: !!cfg.enabled };
    }
    if (acao === 'instrucoes') {
      const p = await find(nome), passos = instructionsOf(p.nome);
      return passos ? { plugin: p.nome, passos, como_agir: HOW_TO_ACT } : { plugin: p.nome, passos: null, nota: 'Este plugin não tem instruções: só avisa.' };
    }
    if (acao === 'ver') {
      const p = await find(nome);
      return { ...describe(p, loadConfig(), watcher.falhas()), pasta: p.dir, arquivos: readPlugin(p), exemplos: await runExamples(p, await others(p.nome)) };
    }
    if (acao === 'gravar') {
      if (!nome || !arquivos || !Object.keys(arquivos).length) throw new Error('informe "nome" e "arquivos" ({"plugin.json": "..."})');
      checkSize(arquivos);
      const existed = (await watcher.lista()).some((p) => p.nome === nome);
      const saved = await savePlugin(nome, arquivos);
      const plugin = await find(nome);
      if (!existed) setSettings(plugin, { ligado: false });        // um plugin novo só vale depois de simulado e ligado
      const ligado = settingsOf(plugin, loadConfig()).ligado;
      if (existed && ligado) setSettings(plugin, { ligado: true });   // mudou valendo: o tempo conta a partir de agora
      return { gravado: nome, ...saved, ligado,
        proximo_passo: ligado ? 'Já está valendo. Confira com acao=simular.' : 'Está desligado: rode acao=simular, mostre o resultado ao usuário e só então acao=ligar.',
        aviso: saved.exemplos.some((e) => !e.ok) ? 'Há exemplo falhando: corrija antes de ligar.' : saved.exemplos.length ? undefined : 'Sem exemplos: grave um que deve avisar e um que não deve.' };
    }
    if (acao === 'simular') {
      if (arquivos) { checkSize(arquivos); return withDraft(nome, arquivos, async ({ plugin, others: rest }) => ({ rascunho: true,
        exemplos: await runExamples(plugin, rest), ...(await watcher.simulate(plugin, { dias, caixas })) })); }
      const p = await find(nome);
      if (p.erro) throw new Error(`o plugin está com erro: ${p.erro}`);
      return watcher.simulate(p, { dias, caixas });
    }
    if (acao === 'ligar' || acao === 'desligar') {
      const p = await find(nome);
      if (acao === 'ligar' && p.erro && !p.regras.length) throw new Error(`o plugin está com erro: ${p.erro}`);
      setSettings(p, { ligado: acao === 'ligar', parametros });
      // se outro processo é o vigia, ele anota em até 1 min
      if (acao === 'ligar' && p.regras.some(startsNow)) await watcher.tick();
      const checks = acao === 'ligar' ? nextChecks(p, loadConfig()) : [];
      return { ...describe(p, loadConfig(), watcher.falhas()), primeira_conferencia: checks.length ? checks : undefined,
        aviso: acao === 'ligar' ? watcherNote() : undefined };
    }
    if (acao === 'remover') {
      const r = removePlugin(nome);
      const cfg = loadConfig();
      if (cfg.plugins?.[nome]) { delete cfg.plugins[nome]; saveConfig(cfg); }
      const back = (await watcher.lista()).find((p) => p.nome === nome);
      return { removido: nome, ...r, agora_vale: back ? 'o plugin de fábrica de mesmo nome' : undefined };
    }
    throw new Error(`ação desconhecida: ${acao} (há: ${ACOES.join(', ')})`);
  };
}
