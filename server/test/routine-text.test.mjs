// Texto de rotina com parâmetros: preencher, padrões, modelo sem cópia e a linha de comando que a tarefa agendada usa.
import { mkdtempSync, mkdirSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';
import { checkValues, loadRoutine, mergeValues, modelExists, placeholders, render } from '../src/routine-text.js';

// formas aceitas
assert.deepEqual(placeholders('a $foco b ${periodo:hoje} c ${foco} US$$ 5 R$ 10 $9 ${x:}'), [
  { nome: 'foco', padrao: undefined }, { nome: 'periodo', padrao: 'hoje' }, { nome: 'x', padrao: '' }]);
let r = render('Resuma $periodo. ${foco:} Fim US$$ 5', { periodo: 'a semana' });
assert.deepEqual([r.texto, r.falta], ['Resuma a semana.  Fim US$ 5', []]);
r = render('$a e ${b:padrão} e $c', { a: '1' });
assert.deepEqual([r.texto, r.falta], ['1 e padrão e $c', ['c']]);
// uma passada só: um valor com $ não vira parâmetro, e nada é executado
r = render('x $a', { a: '$b ${c}', b: 'NÃO' });
assert.equal(r.texto, 'x $b ${c}'); assert.deepEqual(r.sem_uso, ['b']);
// o padrão vale para as outras ocorrências do mesmo parâmetro
assert.equal(render('$z / ${z:padrão}', {}).texto, 'padrão / padrão');
console.log('preencher: $x, ${x}, ${x:padrão}, $$, uma passada ✓');

// valores: nomes simples, só texto, tamanho limitado, null apaga
assert.deepEqual(mergeValues({ a: '1', b: '2' }, { a: null, c: '3' }), { b: '2', c: '3' });
for (const bad of [{ 'Foco': 'x' }, { '1a': 'x' }, { a: 5 }, { a: 'x'.repeat(501) }, Object.fromEntries(Array.from({ length: 21 }, (_, i) => [`p${i}`, 'x']))]) {
  assert.throws(() => checkValues(bad));
}
console.log('valores: validação e mesclagem ✓');

// modelo sem cópia: o texto vem do modelo, os valores da rotina
const root = mkdtempSync(join(tmpdir(), 'owm-rt-'));
const dir = join(root, 'rotinas'), templates = join(root, 'modelos');
mkdirSync(dir); mkdirSync(templates);
writeFileSync(join(templates, 'resumo.md'), 'Resuma o dia. ${foco:}');
writeFileSync(join(dir, 'financeiro.json'), '﻿' + JSON.stringify({ modelo: 'resumo', para: 'a@b.example', parametros: { foco: 'margem', lixo: 5, 'Mau': 'x' } }));
let L = loadRoutine('financeiro', { dir, templates });
assert.deepEqual([L.text, L.modelo, L.proprio, L.values], ['Resuma o dia. ${foco:}', 'resumo', false, { foco: 'margem' }]);
assert.ok(modelExists('resumo', { dir, templates }) && !modelExists('nada', { dir, templates }) && !modelExists('../x', { dir, templates }));
writeFileSync(join(dir, 'financeiro.md'), 'texto próprio $foco');       // o próprio vence o modelo
L = loadRoutine('financeiro', { dir, templates });
assert.deepEqual([L.text, L.proprio], ['texto próprio $foco', true]);
assert.equal(loadRoutine('financeiro', { dir, templates, texto: 'novo' }).text, 'novo');
assert.equal(loadRoutine('sem-nada', { dir, templates }).text, null);
console.log('modelo: texto do modelo, valores da rotina, o próprio texto vence ✓');

// linha de comando, como o rotina.ps1 chama
const cli = (name) => spawnSync(process.execPath, [fileURLToPath(new URL('../src/routine-text.js', import.meta.url)), name, dir, templates], { encoding: 'utf8' });
let c = cli('financeiro');
assert.deepEqual([c.status, c.stdout, c.stderr], [0, 'texto próprio margem', '']);
writeFileSync(join(dir, 'obrigatorio.md'), 'faça $periodo');
c = cli('obrigatorio');
assert.equal(c.status, 2); assert.match(c.stdout, /falta valor para: periodo/); assert.equal(c.stderr, '');
c = cli('sem-nada'); assert.equal(c.status, 2); assert.match(c.stdout, /não há texto/);
c = cli('../fora'); assert.equal(c.status, 2);
console.log('linha de comando: texto pronto ou o motivo na saída padrão, com código 2 ✓');
console.log('TUDO OK');
