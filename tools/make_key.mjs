// Gera a chave da extensão (ID fixo) — a privada fica fora do repositório (extension-key.pem, no .gitignore).
// Uso: node tools/make_key.mjs   → imprime "key" (para o manifest) e o ID resultante.
import { generateKeyPairSync, createHash, createPublicKey } from 'node:crypto';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
const PEM = new URL('../extension-key.pem', import.meta.url);
let pem;
if (existsSync(PEM)) pem = readFileSync(PEM, 'utf8');
else {
  pem = generateKeyPairSync('rsa', { modulusLength: 2048 }).privateKey.export({ type: 'pkcs8', format: 'pem' });
  writeFileSync(PEM, pem);
}
const der = createPublicKey(pem).export({ type: 'spki', format: 'der' });
const id = [...createHash('sha256').update(der).digest('hex').slice(0, 32)].map((c) => String.fromCharCode(97 + parseInt(c, 16))).join('');
console.log(JSON.stringify({ key: der.toString('base64'), id }));
