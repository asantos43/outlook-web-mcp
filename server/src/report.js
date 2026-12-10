// Saídas para pessoas: planilha .xlsx (tools/write_xlsx.py, só biblioteca padrão do Python), CSV para Excel pt-BR e zip.
import { execFile } from 'node:child_process';
import { existsSync, mkdirSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { basename, delimiter, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const TOOLS = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..', 'tools');
const WIN = process.platform === 'win32';

const run = (bin, args, timeout = 300000) => new Promise((res) => {
  execFile(bin, args, { maxBuffer: 16 * 1024 * 1024, windowsHide: true, timeout, encoding: 'utf8',
    env: { ...process.env, PYTHONUTF8: '1', PYTHONIOENCODING: 'utf-8' } }, (e, out, err) => {
    res(e ? { error: (err || e.message || '').toString().trim().slice(-300) } : { out });
  });
});

let PY;
export function findPython() {
  if (PY !== undefined) return PY;
  const env = process.env.OUTLOOK_WEB_MCP_PYTHON;
  if (env && existsSync(env)) return (PY = env);
  const names = WIN ? ['python.exe', 'python3.exe'] : ['python3', 'python'];
  for (const n of names) for (const d of (process.env.PATH || '').split(delimiter)) {
    const p = join(d, n);
    if (d && existsSync(p) && !/WindowsApps/i.test(p)) return (PY = p);   // ignora o atalho da Microsoft Store
  }
  // Fora do PATH (cliente que inicia o servidor com PATH curto): instalação padrão do python.org e Pythons do uv
  if (WIN) {
    const roots = [[join(process.env.LOCALAPPDATA || '', 'Programs', 'Python'), /^Python3\d+$/i],
      [join(process.env.APPDATA || '', 'uv', 'python'), /^cpython-3\.\d+/i]];
    for (const [root, re] of roots) {
      let dirs = [];
      // mais nova primeiro (Python314 antes de Python39)
      try { dirs = readdirSync(root).filter((n) => re.test(n)).sort((a, b) => b.localeCompare(a, 'en', { numeric: true })); } catch { continue; }
      for (const n of dirs) { const p = join(root, n, 'python.exe'); if (existsSync(p)) return (PY = p); }
    }
  }
  return (PY = null);
}

// Confere um .docx/.xlsx/.zip/pasta gerado (tools/check_office.py) e devolve o resumo em JSON, sem abrir o Office.
export async function checkFiles(path) {
  const py = findPython();
  if (!py) return { error: 'Python não encontrado (defina OUTLOOK_WEB_MCP_PYTHON)' };
  if (!existsSync(path)) return { error: `não existe: ${path}` };
  const r = await run(py, ['-I', join(TOOLS, 'check_office.py'), resolve(path)], 120000);
  if (r.error) return { error: r.error };
  try { return JSON.parse(r.out); } catch { return { error: 'resposta inválida do verificador', out: r.out.slice(0, 300) }; }
}

// spec: { sheets: [{ name, columns: [{title, type, width}], rows: [[...]], totals: {Título: 'sum'} }] }
export async function writeXlsx(spec, outPath) {
  const py = findPython();
  if (!py) return { error: 'Python não encontrado (defina OUTLOOK_WEB_MCP_PYTHON): planilha não gerada' };
  mkdirSync(dirname(outPath), { recursive: true });
  const tmp = `${outPath}.spec.json`;
  writeFileSync(tmp, JSON.stringify(spec));
  const r = await run(py, ['-I', join(TOOLS, 'write_xlsx.py'), tmp, outPath]);
  rmSync(tmp, { force: true });
  return r.error ? { error: `planilha: ${r.error}` } : { path: outPath };
}

// .docx (tools/write_docx.py): spec { title, subtitle, footer, blocks: [{type: h1|h2|p|bullets|numbered|kv|table, ...}] }
export async function writeDocx(spec, outPath) {
  const py = findPython();
  if (!py) return { error: 'Python não encontrado (defina OUTLOOK_WEB_MCP_PYTHON): documento Word não gerado' };
  mkdirSync(dirname(outPath), { recursive: true });
  const tmp = `${outPath}.spec.json`;
  writeFileSync(tmp, JSON.stringify(spec));
  const r = await run(py, ['-I', join(TOOLS, 'write_docx.py'), tmp, outPath]);
  rmSync(tmp, { force: true });
  return r.error ? { error: `word: ${r.error}` } : { path: outPath };
}

// CSV que o Excel em português abre direto: separador ";" e BOM UTF-8.
export function writeCsvBr(path, header, rows) {
  const cell = (v) => {
    const s = v == null ? '' : typeof v === 'number' ? String(v).replace('.', ',') : String(v);
    return /[";\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  writeFileSync(path, '﻿' + [header, ...rows].map((r) => r.map(cell).join(';')).join('\r\n') + '\r\n');
  return path;
}

// Zip de uma pasta (a pasta entra como raiz do zip). Python zipfile; se faltar, PowerShell Compress-Archive.
export async function zipDir(dir, zipPath) {
  rmSync(zipPath, { force: true });
  const py = findPython();
  if (py) {
    const r = await run(py, ['-I', '-m', 'zipfile', '-c', zipPath, dir]);
    if (!r.error && existsSync(zipPath)) return { path: zipPath };
  }
  if (WIN) {
    const ps = `Compress-Archive -LiteralPath '${dir.replace(/'/g, "''")}' -DestinationPath '${zipPath.replace(/'/g, "''")}' -Force`;
    const r = await run('powershell.exe', ['-NoProfile', '-Command', ps]);
    if (!r.error && existsSync(zipPath)) return { path: zipPath };
    return { error: `zip: ${r.error || 'falhou'}` };
  }
  return { error: 'zip: Python não encontrado' };
}

export const rel = (base, p) => p.slice(base.length + 1).replace(/\\/g, '/');
export { basename };
