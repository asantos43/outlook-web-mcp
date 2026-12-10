// Arquivos compactados anexados (zip, 7z, rar, tar, tgz, gz, cab, iso): lista, confere limites e extrai num diretório isolado.
// Segurança:
// * antes de extrair, os tamanhos declarados são somados: total, por arquivo, número de itens e taxa de compressão
//   (zip bomb) têm limite;
// * caminhos com ".." ou absolutos, links simbólicos e executáveis não são extraídos (o bsdtar já recusa "..");
// * arquivo com senha não é aberto: é sinalizado (é também um truque comum para o antivírus não enxergar o conteúdo).
import { execFile } from 'node:child_process';
import { existsSync, lstatSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { basename, extname, join, relative, resolve, isAbsolute, sep } from 'node:path';
import * as zlib from 'node:zlib';
const { gunzipSync } = zlib;
const crc32 = zlib.crc32 || (() => -1);   // zlib.crc32 só existe a partir do Node 20.15/22.2; sem ele o 0x7075 é ignorado
import { DANGEROUS_EXT, DISK_EXT } from './risk.js';

export const LIMITS = {
  entries: Number(process.env.OUTLOOK_WEB_MCP_ARCHIVE_MAX_ENTRIES || 2000),
  total: Number(process.env.OUTLOOK_WEB_MCP_ARCHIVE_MAX_MB || 300) * 1024 * 1024,
  single: 150 * 1024 * 1024,
  ratio: 200,               // tamanho extraído / compactado acima disso (e > 20 MB) = provável zip bomb
};

const WIN = process.platform === 'win32';
export function bsdtarPath() {
  if (process.env.OUTLOOK_WEB_MCP_BSDTAR) return process.env.OUTLOOK_WEB_MCP_BSDTAR;
  // no Windows, o tar do PATH pode ser o GNU tar do Git (não abre zip/7z/rar): usa o do sistema (libarchive)
  if (WIN) { const p = join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'tar.exe'); if (existsSync(p)) return p; }
  return 'bsdtar';
}

const run = (bin, args, timeout = 180000) => new Promise((res) => {
  execFile(bin, args, { maxBuffer: 32 * 1024 * 1024, windowsHide: true, timeout, encoding: 'utf8' }, (e, out, err) =>
    res({ code: e ? (e.code ?? 1) : 0, out: out || '', err: String(err || (e && e.code === 'ENOENT' ? `${bin} não encontrado` : e?.message) || '') }));
});

// ---------- zip: índice central lido direto (nomes, tamanhos, senha), sem depender de ferramenta externa ----------

// Nome sem o bit UTF-8 (11): a especificação diz CP437, mas o Windows grava na página OEM local, que no Brasil é a CP850
// (igual à CP437 nas letras 0x80–0xA5; nas outras, a CP850 tem letras acentuadas onde a CP437 tem moldura).
// Exemplo: "Posi\x87ao" = "Posiçao". Em latin1 o 0x87 vira um caractere de controle invisível.
const CP850_HI = 'ÇüéâäàåçêëèïîìÄÅ' +
  'ÉæÆôöòûùÿÖÜø£Ø×ƒ' +
  'áíóúñÑªº¿®¬½¼¡«»' +
  '░▒▓│┤ÁÂÀ©╣║╗╝¢¥┐' +
  '└┴┬├─┼ãÃ╚╔╩╦╠═╬¤' +
  'ðÐÊËÈıÍÎÏ┘┌█▄¦Ì▀' +
  'ÓßÔÒõÕµþÞÚÛÙýÝ¯´' +
  '­±‗¾¶§÷¸°¨·¹³²■ ';
const utf8Strict = new TextDecoder('utf-8', { fatal: true });

// Decide o nome de uma entrada: (1) bit UTF-8 → UTF-8; (2) campo extra 0x7075 (Info-ZIP Unicode Path) com CRC do nome
// original conferido → UTF-8 dele; (3) bytes que já são UTF-8 válido (ferramentas que esquecem o bit) → UTF-8;
// (4) senão CP850.
export function decodeZipName(raw, flags = 0, extra = null) {
  if (flags & 0x800) return raw.toString('utf8');
  if (extra) {
    for (let q = 0; q + 4 <= extra.length;) {
      const id = extra.readUInt16LE(q), len = extra.readUInt16LE(q + 2);
      if (id === 0x7075 && len >= 5 && q + 4 + len <= extra.length && extra[q + 4] === 1 &&
          extra.readUInt32LE(q + 5) === crc32(raw)) return extra.subarray(q + 9, q + 4 + len).toString('utf8');
      q += 4 + len;
    }
  }
  if (!raw.some((b) => b >= 0x80)) return raw.toString('latin1');
  try { return utf8Strict.decode(raw); } catch {}
  let s = '';
  for (const b of raw) s += b < 0x80 ? String.fromCharCode(b) : CP850_HI[b - 0x80];
  return s;
}

function listZip(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) return { error: 'zip corrompido ou incompleto (sem diretório central)' };
  let count = buf.readUInt16LE(eocd + 10), off = buf.readUInt32LE(eocd + 16);
  if (off === 0xffffffff || count === 0xffff) {
    // ZIP64: localizador logo antes do EOCD
    const loc = eocd - 20;
    if (loc >= 0 && buf.readUInt32LE(loc) === 0x07064b50) {
      const z64 = Number(buf.readBigUInt64LE(loc + 8));
      if (buf.readUInt32LE(z64) === 0x06064b50) { count = Number(buf.readBigUInt64LE(z64 + 32)); off = Number(buf.readBigUInt64LE(z64 + 48)); }
    }
  }
  const entries = [];
  for (let i = 0, p = off; i < count && p + 46 <= buf.length; i++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) break;
    const flags = buf.readUInt16LE(p + 8), method = buf.readUInt16LE(p + 10);
    let csize = buf.readUInt32LE(p + 20), size = buf.readUInt32LE(p + 24);
    const nlen = buf.readUInt16LE(p + 28), xlen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32);
    const attr = buf.readUInt32LE(p + 38);
    const raw = buf.subarray(p + 46, p + 46 + nlen);
    const name = decodeZipName(raw, flags, buf.subarray(p + 46 + nlen, p + 46 + nlen + xlen));
    // tamanhos ZIP64 no campo extra
    if (size === 0xffffffff || csize === 0xffffffff) {
      const x = buf.subarray(p + 46 + nlen, p + 46 + nlen + xlen);
      for (let q = 0; q + 4 <= x.length;) {
        const id = x.readUInt16LE(q), len = x.readUInt16LE(q + 2);
        if (id === 1) { let r = q + 4; if (size === 0xffffffff) { size = Number(x.readBigUInt64LE(r)); r += 8; } if (csize === 0xffffffff) csize = Number(x.readBigUInt64LE(r)); break; }
        q += 4 + len;
      }
    }
    const unixMode = attr >>> 16;
    entries.push({ name, size, csize, dir: name.endsWith('/'), encrypted: !!(flags & 1) || method === 99,
      symlink: (unixMode & 0o170000) === 0o120000 });
    p += 46 + nlen + xlen + clen;
  }
  return { format: 'zip', entries };
}

// ---------- outros formatos: bsdtar -tv (tamanho) + -t (nome exato) ----------

async function listTar(path) {
  const bin = bsdtarPath();
  const [v, n] = await Promise.all([run(bin, ['-tvf', path]), run(bin, ['-tf', path])]);
  const err = `${v.err}\n${n.err}`;
  if (/encrypt|passphrase|password/i.test(err)) return { format: extname(path).slice(1), entries: [], encrypted: true };
  if (n.code !== 0 && !n.out.trim()) return { error: (err.trim() || 'formato não reconhecido').split('\n').slice(-2).join(' ').slice(0, 300) };
  const names = n.out.split(/\r?\n/).filter(Boolean), lines = v.out.split(/\r?\n/).filter(Boolean);
  const entries = names.map((name, i) => {
    const m = /^(\S)\S*\s+\d+\s+\S+\s+\S+\s+(\d+)\s/.exec(lines[i] || '');
    return { name, size: m ? Number(m[2]) : 0, dir: m?.[1] === 'd' || name.endsWith('/'), symlink: m?.[1] === 'l', encrypted: false };
  });
  return { format: extname(path).slice(1).toLowerCase(), entries };
}

export async function listArchive(path) {
  const ext = extname(path).toLowerCase(), bytes = statSync(path).size;
  if (ext === '.gz' && !/\.tar\.gz$/i.test(path)) return { format: 'gz', entries: [{ name: basename(path, extname(path)), size: null }], bytes };
  const head = readFileSync(path).subarray(0, 4);
  const r = head[0] === 0x50 && head[1] === 0x4b ? listZip(readFileSync(path)) : await listTar(path);
  return { ...r, bytes, encrypted: r.encrypted || (r.entries || []).some((e) => e.encrypted) };
}

// Confere limites e o que fica de fora. Devolve { ok, refuse, skip: [{name, motivo}] }.
export function plan(list) {
  const files = (list.entries || []).filter((e) => !e.dir);
  const total = files.reduce((s, e) => s + (e.size || 0), 0);
  if (files.length > LIMITS.entries) return { refuse: `${files.length} arquivos dentro (limite ${LIMITS.entries})` };
  if (total > LIMITS.total) return { refuse: `${Math.round(total / 1048576)} MB descompactado (limite ${Math.round(LIMITS.total / 1048576)} MB)` };
  if (list.bytes && total > 20 * 1048576 && total / list.bytes > LIMITS.ratio)
    return { refuse: `taxa de compressão ${Math.round(total / list.bytes)}:1: provável "zip bomb"` };
  const skip = [];
  for (const e of files) {
    const ext = extname(e.name).toLowerCase();
    if (e.symlink) skip.push({ name: e.name, motivo: 'link simbólico' });
    else if (/(^|[\\/])\.\.([\\/]|$)/.test(e.name) || isAbsolute(e.name) || /^[a-z]:/i.test(e.name)) skip.push({ name: e.name, motivo: 'caminho fora da pasta (zip-slip)' });
    else if (DANGEROUS_EXT.has(ext) || DISK_EXT.has(ext)) skip.push({ name: e.name, motivo: `executável/perigoso (${ext}): não extraído` });
    else if ((e.size || 0) > LIMITS.single) skip.push({ name: e.name, motivo: 'grande demais' });
  }
  return { ok: true, total, skip };
}

// Lista de arquivos extraídos (só arquivos regulares, dentro de dest).
function walk(dir, root = dir, out = []) {
  for (const n of readdirSync(dir)) {
    const p = join(dir, n), st = lstatSync(p);
    if (st.isSymbolicLink()) { rmSync(p, { force: true }); continue; }
    if (st.isDirectory()) walk(p, root, out);
    else if (st.isFile()) out.push(p);
  }
  return out;
}

export async function extractArchive(path, dest, list, skip = []) {
  mkdirSync(dest, { recursive: true });
  if (list.format === 'gz') {
    const name = basename(path, extname(path)) || 'conteudo';
    try {
      const out = gunzipSync(readFileSync(path), { maxOutputLength: LIMITS.single });
      writeFileSync(join(dest, name), out);
    } catch (e) { return { error: /Cannot create a Buffer|larger than/i.test(e.message) ? 'conteúdo grande demais' : `gz: ${e.message}` }; }
    return { files: [join(dest, name)] };
  }
  const excl = skip.flatMap((s) => ['--exclude', s.name]);
  // padrões extras (caixa alta/baixa) para executáveis, caso o nome venha diferente do listado
  for (const x of [...DANGEROUS_EXT, ...DISK_EXT]) excl.push('--exclude', `*${x}`, '--exclude', `*${x.toUpperCase()}`);
  const r = await run(bsdtarPath(), ['-xf', path, '-C', dest, '--no-same-owner', ...excl]);
  if (/encrypt|passphrase|password/i.test(r.err)) return { encrypted: true, files: [] };
  const root = resolve(dest);
  const files = existsSync(dest) ? walk(dest).filter((p) => { const rel = relative(root, resolve(p)); return rel && !rel.startsWith('..') && !isAbsolute(rel); }) : [];
  // segunda barreira: remove o que for executável mesmo que tenha escapado do --exclude
  const kept = [];
  for (const f of files) {
    const ext = extname(f).toLowerCase();
    if (DANGEROUS_EXT.has(ext) || DISK_EXT.has(ext)) rmSync(f, { force: true }); else kept.push(f);
  }
  return { files: kept, warning: r.code !== 0 && r.err.trim() ? r.err.trim().split('\n').slice(-2).join(' ').slice(0, 300) : undefined };
}

export const relName = (root, p) => relative(root, p).split(sep).join('/');
