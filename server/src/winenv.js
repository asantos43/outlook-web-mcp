// Alguns clientes MCP (ex. Codex) iniciam o servidor com um ambiente reduzido: só PATH, USERPROFILE, TEMP e poucas outras.
// Sem SystemRoot/LOCALAPPDATA/ProgramFiles, o PowerShell, o tar.exe, o uv e a busca do Edge/Chrome falham.
// Aqui completamos (só o que estiver faltando) com os valores padrão do Windows derivados da pasta do usuário.
// Importado primeiro em index.js, antes de qualquer módulo que leia process.env.
import { homedir } from 'node:os';
import { join } from 'node:path';

export function fillWindowsEnv(env = process.env, home = homedir()) {
  if (process.platform !== 'win32') return [];
  const filled = [];
  const set = (k, v) => { if (!env[k] && v) { env[k] = v; filled.push(k); } };
  const drive = (env.SystemDrive || env.HOMEDRIVE || (home.match(/^[A-Za-z]:/) || ['C:'])[0]);
  set('SystemDrive', drive);
  set('SystemRoot', env.windir || `${drive}\\Windows`);
  set('windir', env.SystemRoot);
  set('ComSpec', join(env.SystemRoot, 'System32', 'cmd.exe'));
  set('ProgramFiles', `${drive}\\Program Files`);
  set('ProgramFiles(x86)', `${drive}\\Program Files (x86)`);
  set('ProgramData', `${drive}\\ProgramData`);
  set('USERPROFILE', home);
  set('LOCALAPPDATA', join(home, 'AppData', 'Local'));
  set('APPDATA', join(home, 'AppData', 'Roaming'));
  set('TEMP', env.TMP || join(env.LOCALAPPDATA, 'Temp'));
  set('TMP', env.TEMP);
  set('PATHEXT', '.COM;.EXE;.BAT;.CMD;.VBS;.JS;.WS;.MSC;.PS1');
  // PowerShell e tar.exe ficam no sistema; sem isso no PATH, "powershell.exe" não é achado
  const sys32 = join(env.SystemRoot, 'System32');
  const parts = (env.PATH || env.Path || '').split(';').filter(Boolean);
  const need = [sys32, join(sys32, 'WindowsPowerShell', 'v1.0'), env.SystemRoot].filter((p) => !parts.some((q) => q.toLowerCase() === p.toLowerCase()));
  if (need.length) {
    env.PATH = [...parts, ...need].join(';');   // no Windows, process.env ignora maiúsculas (PATH = Path)
    filled.push('PATH+');
  }
  return filled;
}

export const filledEnv = fillWindowsEnv();
