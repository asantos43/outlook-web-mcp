// Anexo salvo duas vezes reaproveita o arquivo; conteúdo diferente com o mesmo nome ganha "(2)".
import { mkdtempSync, readdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import assert from 'node:assert/strict';

process.env.OUTLOOK_WEB_MCP_HOME = mkdtempSync(join(tmpdir(), 'owm-dd-'));
const { saveAttachment } = await import('../src/files.js');
const dir = join(process.env.OUTLOOK_WEB_MCP_HOME, 'downloads', 'x');
const att = (txt) => ({ name: 'nota.txt', content_type: 'text/plain', b64: Buffer.from(txt).toString('base64') });
const a = await saveAttachment(dir, att('igual'), { extract: false });
const b = await saveAttachment(dir, att('igual'), { extract: false });
const c = await saveAttachment(dir, att('outro'), { extract: false });
assert.equal(a.path, b.path); assert.notEqual(a.path, c.path); assert.match(c.path, /nota \(2\)\.txt$/);
assert.equal(readdirSync(dir).length, 2);
console.log('anexo repetido reaproveitado, conteúdo diferente vira "(2)" ✓');
console.log('TUDO OK');
