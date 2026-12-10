# Desinstala o Outlook Web MCP: tira o registro do Claude Code e do Codex e apaga a pasta da instalação.
# -RemoveData também apaga %USERPROFILE%\.outlook-web-mcp (token, diário de ações, anexos baixados, relatórios, arquivamentos).
param(
  [string]$InstallDir = (Split-Path -Parent $PSScriptRoot),
  [switch]$RemoveData,
  [switch]$Yes
)
$ErrorActionPreference = 'Stop'
$InstallDir = [IO.Path]::GetFullPath($InstallDir)
if (-not (Test-Path (Join-Path $InstallDir 'server\src\index.js'))) { throw "não parece uma instalação do Outlook Web MCP: $InstallDir" }
Write-Host "Remover o Outlook Web MCP de $InstallDir"
if (-not $Yes) { $r = Read-Host 'Confirmar? [s/N]'; if ($r -notmatch '^[sSyY]') { Write-Host 'Cancelado.'; exit 1 } }

# Só remove um registro que aponta para ESTA instalação (outra cópia, ex. de desenvolvimento, fica intacta).
$short = (New-Object -ComObject Scripting.FileSystemObject).GetFolder($InstallDir).ShortPath
function PointsHere([string]$reg) {
  foreach ($p in @($InstallDir, $short)) {
    # a saída JSON do Codex dobra as barras invertidas
    foreach ($q in @($p, $p.Replace('\', '\\'), $p.Replace('\', '/'))) { if ($reg.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }
  }
  $false
}
$ErrorActionPreference = 'Continue'
# skills copiadas pelo instalador (só as que têm o nosso marcador)
foreach ($root in @((Join-Path $env:USERPROFILE '.claude\skills'), (Join-Path $(if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE '.codex' }) 'skills'))) {
  if (-not (Test-Path $root)) { continue }
  foreach ($d in Get-ChildItem -Directory $root) {
    if (Test-Path (Join-Path $d.FullName '.outlook-web-mcp')) { Remove-Item -Recurse -Force $d.FullName; Write-Host "[ok] skill '$($d.Name)' removida de $root" }
  }
}
# hook de avisos nas configurações do Claude Code (só a entrada que aponta para alerts-hook.mjs)
$hookJs = Join-Path $InstallDir 'tools\claude-hook.mjs'
$nodeExe = @((Join-Path $env:USERPROFILE 'Applications\nodejs-lts\node.exe'), (Get-Command node.exe -ErrorAction SilentlyContinue).Source) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if ((Test-Path $hookJs) -and $nodeExe) { & $nodeExe $hookJs uninstall 2>&1 | ForEach-Object { Write-Host "[ok] $_" } }
$claude =(Get-Command claude.exe, claude.cmd -ErrorAction SilentlyContinue | Select-Object -First 1).Source
if (-not $claude -and (Test-Path "$env:USERPROFILE\.local\bin\claude.exe")) { $claude = "$env:USERPROFILE\.local\bin\claude.exe" }
if ($claude) {
  $reg = & $claude mcp get outlook-web 2>&1 | Out-String
  if (PointsHere $reg) {
    & $claude mcp remove outlook-web --scope user 2>&1 | Out-Null
    Write-Host '[ok] registro removido do Claude Code'
  } elseif ($reg -match 'index\.js') { Write-Host 'O MCP outlook-web do Claude Code não aponta para esta pasta: registro mantido.' }
}
$codex = (Get-Command codex.exe, codex.cmd -ErrorAction SilentlyContinue | Select-Object -First 1).Source
foreach ($p in @((Join-Path $env:LOCALAPPDATA 'Programs\OpenAI\Codex\bin\codex.exe'), (Join-Path $env:APPDATA 'npm\codex.cmd'))) { if (-not $codex -and (Test-Path $p)) { $codex = $p } }
if ($codex) {
  $reg = & $codex mcp get outlook-web --json 2>&1 | Out-String
  if (PointsHere $reg) {
    & $codex mcp remove outlook-web 2>&1 | Out-Null
    Write-Host '[ok] registro removido do Codex'
  } elseif ($reg -match 'index\.js') { Write-Host 'O MCP outlook-web do Codex não aponta para esta pasta: registro mantido.' }
}
$ErrorActionPreference = 'Stop'
Set-Location $env:USERPROFILE
Remove-Item -Recurse -Force $InstallDir
Write-Host "[ok] pasta apagada: $InstallDir"

$data = Join-Path $env:USERPROFILE '.outlook-web-mcp'
if ($RemoveData -and (Test-Path $data)) {
  $ok = $Yes -or ((Read-Host "Apagar também $data (token, anexos baixados, relatórios, arquivamentos)? [s/N]") -match '^[sSyY]')
  if ($ok) { Remove-Item -Recurse -Force $data; Write-Host "[ok] dados apagados: $data" }
} elseif (Test-Path $data) { Write-Host "Dados mantidos em $data (use -RemoveData para apagar)." }
Write-Host 'Falta só remover a extensão "Outlook Web MCP" em edge://extensions (ou chrome://extensions).'
