// Diagnóstico da instalação: node src/index.js --doctor  (usado pelo instalador; não abre a ponte nem o MCP)
// Mostra cada dependência, se foi encontrada e para que serve. Saída em texto; --json para máquina.
import { execFileSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { findPdftotext, markitdownCommand } from './docs.js';
import { findPython } from './report.js';
import { bsdtarPath } from './archive.js';
import { mpCmdRunPath } from './scan.js';
import { FILE, loadConfig } from './config.js';

const tryRun = (bin, args) => { try { return execFileSync(bin, args, { encoding: 'utf8', timeout: 60000, windowsHide: true, stdio: ['ignore', 'pipe', 'ignore'] }).trim(); } catch { return null; } };

export function doctor({ json = false } = {}) {
  const WIN = process.platform === 'win32';
  const rows = [];
  const add = (name, ok, detail, need) => rows.push({ name, ok: !!ok, detail: detail || '', need });
  const nodeMajor = Number(process.versions.node.split('.')[0]);
  add('Node.js', nodeMajor >= 20, `v${process.versions.node} (${process.execPath})`, 'obrigatório (≥ 20)');
  const pdf = findPdftotext();
  add('pdftotext', pdf, pdf || 'não encontrado', 'obrigatório para ler PDF (boletos, notas)');
  const py = findPython();
  add('Python', py, py ? `${py} ${tryRun(py, ['--version']) || ''}`.trim() : 'não encontrado', 'planilhas Excel (xlsx) e zip');
  const md = markitdownCommand();
  add('uv / MarkItDown', md, md ? md.bin : 'não encontrado', 'Word, Excel, PowerPoint, .msg');
  const tar = bsdtarPath();
  add('tar (libarchive)', tar && (tar === 'bsdtar' || existsSync(tar)), tar, 'abrir compactados (zip, 7z, rar)');
  const mp = mpCmdRunPath();
  add('Microsoft Defender', mp, mp || 'MpCmdRun.exe não encontrado', 'antivírus nos anexos (opcional)');
  if (WIN) {
    const langs = tryRun('powershell.exe', ['-NoProfile', '-Command',
      'Add-Type -AssemblyName System.Runtime.WindowsRuntime; $null=[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]; ([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object LanguageTag) -join ","']);
    add('OCR do Windows', langs, langs ? `idiomas: ${langs}` : 'indisponível', 'PDF digitalizado e fotos (pt-BR recomendado)');
  }
  let cfg; try { cfg = loadConfig(); } catch { cfg = null; }
  add('Modo', cfg, cfg?.modo === 'navegador' ? 'navegador (sem extensão)' : 'extensão do navegador', 'como o Outlook Web é alcançado');
  add('Pareamento', cfg?.token, cfg ? `porta ${cfg.port}, ${FILE}` : 'sem configuração', 'token para a extensão');
  if (json) { console.log(JSON.stringify(rows)); return rows; }
  for (const r of rows) console.log(`${r.ok ? '[ok]   ' : '[falta]'} ${r.name.padEnd(20)} ${r.detail}${r.ok ? '' : `  → ${r.need}`}`);
  return rows;
}
