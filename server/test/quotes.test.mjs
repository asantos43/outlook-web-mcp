// strip_quotes com o texto como o OWA devolve (CRLF) e o cabeçalho do Outlook em português ("Enviada em:").
import assert from 'node:assert/strict';
import { stripQuotes } from '../src/quotes.js';

const crlf = (s) => s.replace(/\n/g, '\r\n');
let r = stripQuotes(crlf('Prezados,\n\nSeguem as notas.\n\nAtt,\nCris\n\nDe: Marta <c@x.com>\nEnviada em: quinta-feira, 5 de novembro de 2026 14:07\nPara: a@b.com\nAssunto: RES: x\n\nTexto antigo\n\nDe: Outro\nEnviada em: ontem\n\nMais antigo'));
assert.equal(r.text, 'Prezados,\n\nSeguem as notas.\n\nAtt,\nCris');
console.log('CRLF + "Enviada em:" cortado na primeira citação ✓');

r = stripQuotes(crlf('Ok!\n\nOn Mon, 1 Dec 2026 at 10:00, Ana <a@b.com> wrote:\n> antigo'));
assert.equal(r.text, 'Ok!');
r = stripQuotes('Sem citação nenhuma.');
assert.equal(r.text, 'Sem citação nenhuma.'); assert.equal(r.cut_at, undefined);
console.log('"wrote:" e texto sem citação ✓');
console.log('TUDO OK');
