// outlook_routines sem tocar no Agendador: o script é trocado por um falso que guarda o que seria feito.
import { mkdtempSync, readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';
import { createRoutines } from '../src/routines.js';

const root = mkdtempSync(join(tmpdir(), 'owm-rot-'));
const dir = join(root, 'rotinas'), templates = join(root, 'modelos');
mkdirSync(templates);
writeFileSync(join(templates, 'resumo-diario.md'), 'texto pronto');
const tasks = new Map(), calls = [];
const run = async (args) => {
  if (args[0] === '-Estado') return JSON.stringify([...tasks.values()]);
  calls.push(args);
  const get = (flag) => args[args.indexOf(flag) + 1];
  const name = get('-Nome');
  if (args.includes('-Registrar')) tasks.set(name, { nome: name, estado: tasks.get(name)?.estado || 'Ready', hora: get('-Hora'), dias: get('-Dias').split(','), proxima: '2026-12-09 18:00' });
  if (args.includes('-Pausar')) tasks.get(name).estado = 'Disabled';
  if (args.includes('-Retomar')) tasks.get(name).estado = 'Ready';
  if (args.includes('-Remover')) tasks.delete(name);
  return '';
};
const r = createRoutines({ dir, templates, run, platform: 'win32' });
const apply = async (a) => { const p = await r(a); assert.ok(p.confirm_needed, JSON.stringify(p)); return r({ ...a, confirm_token: p.confirm_token }); };

let x = await r({ acao: 'listar' });
assert.deepEqual([x.rotinas, x.modelos_prontos], [[], ['resumo-diario']]);

// criar: prévia primeiro, nada feito; depois, só para a própria conta
const p = await r({ acao: 'criar', nome: 'resumo-diario' });
assert.deepEqual([p.confirm_needed, p.envia_para, p.texto_final, calls.length], [true, 'a sua própria conta', 'texto pronto', 0]);
x = await r({ acao: 'criar', nome: 'resumo-diario', confirm_token: p.confirm_token });
assert.deepEqual(calls.at(-1), ['-Nome', 'resumo-diario', '-Registrar', '-Hora', '18:00', '-Dias', 'seg,ter,qua,qui,sex', '-SoParaMim']);
assert.equal(x.agendada.hora, '18:00');
assert.ok(!calls.flat().includes('-Para'), 'a ferramenta nunca passa destinatário');
await assert.rejects(r({ acao: 'criar', nome: 'resumo-diario' }), /já existe/);
await assert.rejects(r({ acao: 'criar', nome: 'resumo-diario', confirm_token: p.confirm_token }), /já existe/);
console.log('criar: prévia, token e envio só para a própria conta ✓');

// token não serve para outro pedido nem depois de a rotina mudar
const q = await r({ acao: 'horario', nome: 'resumo-diario', hora: '17:00', dias: ['sex'] });
await assert.rejects(r({ acao: 'horario', nome: 'resumo-diario', hora: '07:00', dias: ['sex'], confirm_token: q.confirm_token }), /mudou/);
const g = await r({ acao: 'gravar', nome: 'resumo-diario', texto: 'texto novo' });
writeFileSync(join(dir, 'resumo-diario.md'), 'mexido por fora');
await assert.rejects(r({ acao: 'gravar', nome: 'resumo-diario', texto: 'texto novo', confirm_token: g.confirm_token }), /mudou/);
await apply({ acao: 'gravar', nome: 'resumo-diario', texto: 'texto novo' });
assert.equal(readFileSync(join(dir, 'resumo-diario.md'), 'utf8'), 'texto novo');
x = await apply({ acao: 'horario', nome: 'resumo-diario', dias: ['sex'] });
assert.deepEqual([x.agendada.dias, x.agendada.hora], [['sex'], '18:00']);
assert.ok(!calls.at(-1).includes('-SoParaMim'), 'mudar o horário mantém o destino que o usuário definiu');
x = await apply({ acao: 'pausar', nome: 'resumo-diario' });
assert.deepEqual([x.agendada.pausada, x.agendada.proxima], [true, undefined]);
x = await apply({ acao: 'retomar', nome: 'resumo-diario' });
assert.equal(x.agendada.pausada, undefined);
console.log('gravar, horário, pausar e retomar com prévia ✓');

// o destino definido pelo usuário aparece nas prévias; log vira status
writeFileSync(join(dir, 'resumo-diario.json'), '﻿{"para":"eu@outra.example"}');
writeFileSync(join(dir, 'resumo-diario.log'), '=== 2026-12-08 18:00 | saída 0 | ok\r\nenviado\r\n=== 2026-12-09 09:00 | saída 0 | ok | sem enviar\r\nrelatório de teste\r\n');
x = await r({ acao: 'ver', nome: 'resumo-diario' });
assert.deepEqual([x.envia_para, x.ultima_execucao, x.ultimo_teste], ['eu@outra.example', { quando: '2026-12-08 18:00', entregou: true }, { quando: '2026-12-09 09:00', ok: true }]);
assert.deepEqual([x.ultimo_log.sem_enviar, x.ultimo_log.texto], [true, 'relatório de teste']);
assert.equal((await r({ acao: 'pausar', nome: 'resumo-diario' })).envia_para, 'eu@outra.example');
console.log('status e destino a partir dos arquivos ✓');

x = await r({ acao: 'testar', nome: 'resumo-diario' });
assert.deepEqual([x.envia_email, calls.at(-1)], [false, ['-Nome', 'resumo-diario', '-SemEnviar', '-EmSegundoPlano']]);
await assert.rejects(r({ acao: 'testar', nome: 'resumo-diario' }), /já está rodando/);
assert.equal((await r({ acao: 'listar' })).rotinas[0].rodando_agora, 'teste (sem enviar)');
console.log('testar roda sem enviar, uma vez por vez ✓');

await apply({ acao: 'remover', nome: 'resumo-diario' });
assert.equal(tasks.size, 0); assert.ok(existsSync(join(dir, 'resumo-diario.md')));
await assert.rejects(r({ acao: 'pausar', nome: 'resumo-diario' }), /não está agendada/);
await assert.rejects(r({ acao: 'criar', nome: '../fora', texto: 'x' }), /informe nome/);
await assert.rejects(r({ acao: 'criar', nome: 'outra' }), /informe texto/);
await assert.rejects(r({ acao: 'criar', nome: 'outra', texto: 'x', hora: '25:00' }), /HH:MM/);
await assert.rejects(createRoutines({ dir, templates, run, platform: 'linux' })({ acao: 'listar' }), /Windows/);
// recriar uma rotina que teve destino próprio volta a enviar só para a própria conta
await apply({ acao: 'criar', nome: 'resumo-diario' });
assert.ok(calls.at(-1).includes('-SoParaMim'));
console.log('remover, validações e recriação ✓');
// parâmetros e modelo: a rotina é só texto + valores, sem copiar o modelo
writeFileSync(join(templates, 'base.md'), 'Resuma $periodo. ${foco:}');
await assert.rejects(r({ acao: 'criar', nome: 'semanal', modelo: 'base' }), /falta valor para: periodo/);
await assert.rejects(r({ acao: 'criar', nome: 'semanal', modelo: 'nao-existe' }), /modelo desconhecido/);
await assert.rejects(r({ acao: 'criar', nome: 'semanal', modelo: 'base', parametros: { Mau: 'x' } }), /nome de parâmetro inválido/);
const a1 = { acao: 'criar', nome: 'semanal', modelo: 'base', parametros: { periodo: 'a semana' }, hora: '17:00', dias: ['sex'] };
const pa = await r(a1);
assert.deepEqual([pa.texto_final, pa.modelo, existsSync(join(dir, 'semanal.json'))], ['Resuma a semana. ', 'base', false], 'a prévia não grava nada');
await assert.rejects(r({ ...a1, parametros: { periodo: 'o mês' }, confirm_token: pa.confirm_token }), /mudou|inválido/);
x = await apply(a1);
assert.deepEqual(JSON.parse(readFileSync(join(dir, 'semanal.json'), 'utf8')), { modelo: 'base', parametros: { periodo: 'a semana' } });
assert.ok(!existsSync(join(dir, 'semanal.md')), 'o texto do modelo não é copiado');
assert.deepEqual([calls.at(-1).includes('-SoParaMim'), calls.at(-1).includes('-Para'), x.modelo], [true, false, 'base']);
x = await r({ acao: 'ver', nome: 'semanal' });
assert.deepEqual([x.texto_final, x.modelo, x.parametros.map((q) => [q.nome, q.valor, q.padrao])], ['Resuma a semana. ', 'base', [['periodo', 'a semana', undefined], ['foco', undefined, '']]]);
// o modelo muda e a rotina acompanha; o destino que o usuário definiu não é tocado ao mudar valores
writeFileSync(join(templates, 'base.md'), 'Resumo de $periodo, melhorado. ${foco:}');
writeFileSync(join(dir, 'semanal.json'), JSON.stringify({ ...JSON.parse(readFileSync(join(dir, 'semanal.json'), 'utf8')), para: 'a@b.example,c@d.example' }));
assert.match((await r({ acao: 'ver', nome: 'semanal' })).texto_final, /melhorado/);
await assert.rejects(apply({ acao: 'gravar', nome: 'semanal', parametros: { periodo: null } }), /falta valor para: periodo/);
const g2 = await r({ acao: 'gravar', nome: 'semanal', parametros: { foco: 'margem' } });
assert.equal(g2.texto_final, 'Resumo de a semana, melhorado. margem');
await r({ acao: 'gravar', nome: 'semanal', parametros: { foco: 'margem' }, confirm_token: g2.confirm_token });
assert.deepEqual(JSON.parse(readFileSync(join(dir, 'semanal.json'), 'utf8')), { modelo: 'base', parametros: { periodo: 'a semana', foco: 'margem' }, para: 'a@b.example,c@d.example' });
assert.equal((await r({ acao: 'ver', nome: 'semanal' })).envia_para, 'a@b.example, c@d.example');
await assert.rejects(r({ acao: 'gravar', nome: 'semanal' }), /informe texto e\/ou parametros/);
// um teste com valor faltando avisa já, e não só no log da madrugada
writeFileSync(join(dir, 'semanal.md'), 'Resuma $periodo e $novo');
await assert.rejects(r({ acao: 'testar', nome: 'semanal' }), /falta valor para: novo/);
console.log('parâmetros e modelo: prévia, valores gravados à parte, texto do modelo não copiado ✓');
console.log('TUDO OK');
