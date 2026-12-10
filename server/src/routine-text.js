// Texto de rotina com parâmetros, como uma skill com $ARGUMENTS: o usuário cria o próprio "comando" só com texto, sem código.
//
//   $foco            valor obrigatório            ${foco}           o mesmo
//   ${foco:padrão}   usa "padrão" se não houver valor (pode ser vazio: ${foco:})
//   $$               um cifrão literal (ex.: "US$$ 100")
//
// Os valores ficam em <rotina>.json ("parametros") e a rotina pode usar o texto de um modelo ("modelo"), sem copiá-lo: o que
// o pacote melhorar no modelo chega à rotina, e o que é do usuário fica só nos valores. O valor é só texto colocado no
// lugar (uma passada, nada é executado) e nunca é destinatário: isso continua só em -Para.
//
// Usado pelo servidor (outlook_routines) e pela própria tarefa agendada (tools/rotina.ps1 chama este arquivo).
import { existsSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

export const PARAM_NAME = /^[a-z][a-z0-9_]{0,29}$/;
export const MAX_PARAMS = 20;
export const MAX_VALUE = 500;
export const MAX_RENDERED = 12000;
const ROUTINE_NAME = /^[a-z0-9][a-z0-9-]{0,39}$/;
const TOKEN = /\$(?:(\$)|\{([a-z][a-z0-9_]{0,29})(?::([^}]*))?\}|([a-z][a-z0-9_]{0,29}))/g;

// Os parâmetros que o texto usa: [{ nome, padrao }] (padrao indefinido = obrigatório).
export function placeholders(text) {
  const found = new Map();
  for (const m of String(text ?? '').matchAll(TOKEN)) {
    if (m[1]) continue;
    const nome = m[2] || m[4];
    const padrao = m[2] !== undefined && m[3] !== undefined ? m[3] : found.get(nome)?.padrao;
    found.set(nome, { nome, padrao });
  }
  return [...found.values()];
}

// Confere os valores recebidos: nomes simples, só texto, tamanho limitado.
export function checkValues(values) {
  const out = {};
  const entries = Object.entries(values || {});
  if (entries.length > MAX_PARAMS) throw new Error(`no máximo ${MAX_PARAMS} parâmetros`);
  for (const [k, v] of entries) {
    if (!PARAM_NAME.test(k)) throw new Error(`nome de parâmetro inválido: "${k.slice(0, 40)}" (minúsculas, números e _, começando por letra)`);
    if (typeof v !== 'string') throw new Error(`o valor de "${k}" precisa ser texto`);
    if (v.length > MAX_VALUE) throw new Error(`o valor de "${k}" passa de ${MAX_VALUE} caracteres`);
    out[k] = v;
  }
  return out;
}

// Aplica null para apagar e texto para definir, sobre os valores que já existem.
export function mergeValues(current, patch) {
  const next = { ...(current || {}) };
  for (const [k, v] of Object.entries(patch || {})) { if (v === null) delete next[k]; else next[k] = v; }
  return checkValues(next);
}

export function render(text, values = {}) {
  const info = new Map(placeholders(text).map((p) => [p.nome, p]));
  const falta = [];
  const out = String(text ?? '').replace(TOKEN, (all, dollar, n1, _def, n2) => {
    if (dollar) return '$';
    const nome = n1 || n2;
    const v = values[nome];
    if (typeof v === 'string') return v;
    const padrao = info.get(nome)?.padrao;
    if (padrao !== undefined) return padrao;
    if (!falta.includes(nome)) falta.push(nome);
    return all;
  });
  return { texto: out, falta, sem_uso: Object.keys(values || {}).filter((k) => !info.has(k)) };
}

export const missingMessage = (falta) =>
  `falta valor para: ${falta.join(', ')}. Informe em parametros (ex.: {"${falta[0]}": "..."}) ou ponha um padrão no texto: \${${falta[0]}:padrão}`;

const readText = (path) => (existsSync(path) ? readFileSync(path, 'utf8').replace(/^﻿/, '') : null);

// O que a rotina vai usar: o texto próprio (<nome>.md) ou o do modelo (da pasta do usuário ou do pacote), e os valores.
// over.texto / over.modelo mostram como ficaria depois de uma mudança ainda não aplicada.
export function loadRoutine(name, { dir, templates, ...over }) {
  let meta = {};
  try { meta = JSON.parse(readText(join(dir, `${name}.json`)) || '{}') || {}; } catch { meta = {}; }
  const saved = typeof meta.modelo === 'string' && ROUTINE_NAME.test(meta.modelo) ? meta.modelo : undefined;
  const modelo = over.modelo !== undefined ? over.modelo : saved;
  const base = modelo || name;
  const own = over.texto ?? readText(join(dir, `${name}.md`));
  const text = own ?? readText(join(dir, `${base}.md`)) ?? readText(join(templates, `${base}.md`));
  const values = {};
  for (const [k, v] of Object.entries(meta.parametros || {})) if (PARAM_NAME.test(k) && typeof v === 'string') values[k] = v;
  return { text, proprio: own != null, modelo, values };
}

export const modelExists = (name, { dir, templates }) =>
  ROUTINE_NAME.test(name) && (existsSync(join(dir, `${name}.md`)) || existsSync(join(templates, `${name}.md`)));

// linha de comando (tools/rotina.ps1): routine-text.js <nome> <pasta das rotinas> <pasta dos modelos>
// Escreve o texto pronto; se não der, escreve o motivo e sai com 2 (tudo na saída padrão: o PowerShell 5 trata o erro padrão como falha).
if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const [, , name, dir, templates] = process.argv;
  try {
    if (!ROUTINE_NAME.test(name || '')) throw new Error('nome de rotina inválido');
    const r = loadRoutine(name, { dir, templates });
    if (!r.text) throw new Error(`não há texto para a rotina '${name}': grave um (outlook_routines acao=gravar) ou indique um modelo`);
    const done = render(r.text, r.values);
    if (done.falta.length) throw new Error(missingMessage(done.falta));
    process.stdout.write(done.texto);
  } catch (e) { process.stdout.write(String(e.message)); process.exitCode = 2; }
}
