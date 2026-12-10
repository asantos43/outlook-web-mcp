# Instalador do Outlook Web MCP para Windows 11 (não precisa de administrador).
#
# O que faz:
#   1. copia servidor, extensão e ferramentas para uma pasta da conta do usuário (padrão: %USERPROFILE%\outlook-web-mcp);
#   2. confere as dependências e instala o que faltar, tudo dentro da conta do usuário:
#        Node.js >= 20 (portátil, conferido pelo SHA-256 oficial), pdftotext (Poppler, portátil),
#        uv + Python 3.12 + MarkItDown (opcionais: planilhas e Word/Excel/PowerPoint), Claude Code (se nenhum agente);
#   3. instala os pacotes do servidor (npm ci), gera o token de pareamento e registra o MCP nos agentes:
#        Claude Code e/ou Codex (OpenAI), conforme -Agent (padrão: todos os que estiverem instalados);
#   4. abre uma janela para entrar na conta (ou, com -Mode extensao, o navegador para carregar a extensão e colar o token).
# Rodar de novo atualiza a instalação (o token e os dados em %USERPROFILE%\.outlook-web-mcp são mantidos).
#
# Uso: Instalar.cmd   (ou: powershell -ExecutionPolicy Bypass -File installer\install.ps1 [opções])
#      Instalar.cmd -Agent codex   (só o Codex)   |   -Agent all   (Claude Code e Codex)
param(
  [ValidateSet('auto', 'claude', 'codex', 'all')]
  [string]$Agent = 'auto', # auto: registra em todos os agentes instalados; sem nenhum, oferece instalar o Claude Code
  [string]$InstallDir = (Join-Path $env:USERPROFILE 'outlook-web-mcp'),
  [ValidateSet('', 'extensao', 'navegador')]
  [string]$Mode = '',      # como alcançar o Outlook; vazio mantém o atual (padrão: navegador). extensao = com a extensão
  [switch]$Yes,            # não pergunta: instala o que faltar
  [switch]$SkipOptional,   # não instala uv/Python/MarkItDown
  [switch]$NoRegister,     # não registra em nenhum agente (testes)
  [switch]$NoBrowser,      # não abre o navegador (testes)
  [switch]$Portable,       # força Node e pdftotext portáteis mesmo se já houver no sistema (testes)
  [int]$AlertsBackgroundMs = 0  # >0: o Claude Code passa chamadas MCP longas para segundo plano após N ms (avisos sem esperar 2 min; vale para todas)
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$UA = @{ 'User-Agent' = 'outlook-web-mcp-installer' }

function Step($t) { Write-Host ''; Write-Host "== $t" -ForegroundColor Cyan }
function Ok($t) { Write-Host "   [ok] $t" -ForegroundColor Green }
function Warn($t) { Write-Host "   [atenção] $t" -ForegroundColor Yellow }
function Info($t) { Write-Host "   $t" }
function Ask($q) {
  if ($Yes) { return $true }
  $r = Read-Host "   $q [S/n]"
  return ($r -eq '' -or $r -match '^[sSyY]')
}
# Programas externos: erro só pelo código de saída (no PowerShell 5.1, texto no stderr com 'Stop' vira exceção)
function Run([string]$exe, [string[]]$argv, [switch]$Quiet) {
  $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
  try {
    if ($Quiet) { $out = & $exe @argv 2>&1 | Out-String } else { & $exe @argv | Out-Host; $out = '' }
    return @{ code = $LASTEXITCODE; out = $out }
  } finally { $ErrorActionPreference = $old }
}
function Download($url, $file) { Invoke-WebRequest -Uri $url -OutFile $file -UseBasicParsing -Headers $UA }

$Src = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path (Join-Path $Src 'server\package.json'))) { throw "Pacote incompleto: não achei server\package.json em $Src" }
$version = (Get-Content (Join-Path $Src 'server\package.json') -Raw | ConvertFrom-Json).version
$arch = if ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64') { 'arm64' } else { 'x64' }
$InstallDir = [IO.Path]::GetFullPath($InstallDir)
$Index = Join-Path $InstallDir 'server\src\index.js'
$envs = [ordered]@{}   # variáveis passadas ao MCP no registro (caminhos de dependências portáteis)

Write-Host "Outlook Web MCP ${version}: instalação em $InstallDir" -ForegroundColor White
$build = [Environment]::OSVersion.Version.Build
if ($build -lt 22000) { Warn "Windows build ${build}: feito para Windows 11 (no 10 deve funcionar, mas não foi testado)." }

# ---------------------------------------------------------------- 1. arquivos
Step 'Copiando arquivos'
$upgrade = Test-Path $Index
New-Item -ItemType Directory -Force $InstallDir | Out-Null
if ([IO.Path]::GetFullPath($Src).TrimEnd('\') -ieq $InstallDir.TrimEnd('\')) {
  Info 'rodando de dentro da pasta de instalação: nada a copiar'
} else {
  foreach ($d in @('server\src', 'server\skills', 'server\plugins', 'extension', 'tools', 'installer', 'docs')) {
    $to = Join-Path $InstallDir $d
    if (Test-Path $to) { Remove-Item -Recurse -Force $to }
    New-Item -ItemType Directory -Force (Split-Path $to) | Out-Null
    Copy-Item -Recurse (Join-Path $Src $d) $to
  }
  foreach ($f in @('server\package.json', 'server\package-lock.json', 'README.md', 'CHANGELOG.md')) {
    if (Test-Path (Join-Path $Src $f)) { Copy-Item -Force (Join-Path $Src $f) (Join-Path $InstallDir $f) }
  }
  Set-Content -Encoding ASCII (Join-Path $InstallDir 'Desinstalar.cmd') "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -File `"%~dp0installer\uninstall.ps1`" %*`r`npause"
  Set-Content -Encoding ASCII (Join-Path $InstallDir 'Atualizar-ou-reparar.cmd') "@echo off`r`npowershell.exe -NoProfile -ExecutionPolicy Bypass -File `"%~dp0installer\install.ps1`" %*`r`npause"
}
Get-ChildItem -Recurse -File $InstallDir -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
Ok "arquivos em $InstallDir$(if ($upgrade) { ' (atualização)' })"

# ---------------------------------------------------------------- 2. Node.js
Step 'Node.js (>= 20)'
function NodeMajor($exe) { try { [int]((& $exe -p 'process.versions.node' 2>$null) -split '\.')[0] } catch { 0 } }
$node = $null
$portableNode = Join-Path $InstallDir 'node\node.exe'
if ((Test-Path $portableNode) -and (NodeMajor $portableNode) -ge 20) { $node = $portableNode }
elseif (-not $Portable) {
  $c = Get-Command node.exe -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($c -and (NodeMajor $c.Source) -ge 20) { $node = $c.Source }
}
if (-not $node) {
  Info 'Node.js >= 20 não encontrado: baixando a versão LTS portátil (nodejs.org) para a pasta da instalação'
  $idx = Invoke-RestMethod -Uri 'https://nodejs.org/dist/index.json' -Headers $UA   # PS 5.1: array vem como um objeto só
  $rel = $idx | ForEach-Object { $_ } | Where-Object { $_.lts -and ($_.files -contains "win-$arch-zip") } | Select-Object -First 1
  $name = "node-$($rel.version)-win-$arch"
  $zip = Join-Path $env:TEMP "$name.zip"
  Download "https://nodejs.org/dist/$($rel.version)/$name.zip" $zip
  $sumFile = Join-Path $env:TEMP "owm-node-SHASUMS256.txt"
  Download "https://nodejs.org/dist/$($rel.version)/SHASUMS256.txt" $sumFile
  $sums = Get-Content $sumFile -Raw; Remove-Item $sumFile -Force
  $line = ($sums -split "`n") | Where-Object { $_ -match "\s$([regex]::Escape("$name.zip"))\s*$" } | Select-Object -First 1
  $expected = ($line -split '\s+')[0]
  $actual = (Get-FileHash $zip -Algorithm SHA256).Hash
  if (-not $expected -or $actual -ne $expected) { Remove-Item $zip -Force; throw "SHA-256 do Node.js não confere ($actual <> $expected): download abortado" }
  $tmp = Join-Path $env:TEMP "owm-node-$([guid]::NewGuid().ToString('N'))"
  Expand-Archive $zip $tmp
  if (Test-Path (Join-Path $InstallDir 'node')) { Remove-Item -Recurse -Force (Join-Path $InstallDir 'node') }
  Move-Item (Join-Path $tmp $name) (Join-Path $InstallDir 'node')
  Remove-Item -Recurse -Force $tmp, $zip
  $node = $portableNode
  Ok "Node.js $($rel.version) portátil (SHA-256 conferido)"
} else { Ok "$node (v$(& $node -p 'process.versions.node'))" }
$nodeDir = Split-Path $node
$env:Path = "$nodeDir;$env:Path"

# ---------------------------------------------------------------- 3. pacotes do servidor
Step 'Pacotes do servidor (npm ci)'
$npm = Join-Path $nodeDir 'npm.cmd'
if (-not (Test-Path $npm)) { $npm = (Get-Command npm.cmd -ErrorAction Stop).Source }
Push-Location (Join-Path $InstallDir 'server')
try {
  $r = Run $npm @('ci', '--omit=dev', '--no-audit', '--no-fund', '--loglevel=error') -Quiet
  if ($r.code -ne 0) { Write-Host $r.out; throw 'npm ci falhou' }
} finally { Pop-Location }
Ok 'dependências instaladas'

function Doctor { $o = Run $node @($Index, '--doctor', '--json') -Quiet; ($o.out.Trim() -split "`n" | Select-Object -Last 1) | ConvertFrom-Json }
function Has($rows, $name) { [bool]($rows | Where-Object { $_.name -eq $name -and $_.ok }) }

# ---------------------------------------------------------------- 4. pdftotext
Step 'pdftotext (leitura de PDF: boletos e notas)'
$pdfLocal = Get-ChildItem -Recurse -Filter pdftotext.exe (Join-Path $InstallDir 'poppler') -ErrorAction SilentlyContinue | Select-Object -First 1
if ($pdfLocal) { $env:OUTLOOK_WEB_MCP_PDFTOTEXT = $pdfLocal.FullName }
$rows = Doctor
if ((Has $rows 'pdftotext') -and -not ($Portable -and -not $pdfLocal)) {
  if ($pdfLocal) { $envs['OUTLOOK_WEB_MCP_PDFTOTEXT'] = $pdfLocal.FullName }
  Ok ($rows | Where-Object name -eq 'pdftotext').detail
} else {
  Info 'baixando o Poppler para Windows (github.com/oschwartz10612/poppler-windows) para a pasta da instalação'
  $rel = Invoke-RestMethod -Uri 'https://api.github.com/repos/oschwartz10612/poppler-windows/releases/latest' -Headers $UA
  $asset = $rel.assets | Where-Object { $_.name -like 'Release-*.zip' } | Select-Object -First 1
  if (-not $asset) { throw 'não achei o pacote do Poppler na última versão' }
  $zip = Join-Path $env:TEMP $asset.name
  Download $asset.browser_download_url $zip
  if ($asset.digest -match '^sha256:(.+)$') {
    if ((Get-FileHash $zip -Algorithm SHA256).Hash -ne $Matches[1]) { Remove-Item $zip -Force; throw 'SHA-256 do Poppler não confere: download abortado' }
  }
  $pdir = Join-Path $InstallDir 'poppler'
  if (Test-Path $pdir) { Remove-Item -Recurse -Force $pdir }
  Expand-Archive $zip $pdir; Remove-Item $zip -Force
  $exe = Get-ChildItem -Recurse -Filter pdftotext.exe $pdir | Select-Object -First 1
  if (-not $exe) { throw 'pdftotext.exe não veio no pacote do Poppler' }
  $env:OUTLOOK_WEB_MCP_PDFTOTEXT = $exe.FullName; $envs['OUTLOOK_WEB_MCP_PDFTOTEXT'] = $exe.FullName
  Ok "Poppler $($rel.tag_name): $($exe.FullName)"
}

# ---------------------------------------------------------------- 5. uv, Python, MarkItDown (opcionais)
Step 'Opcionais: Python (planilhas Excel) e MarkItDown (Word, Excel, PowerPoint)'
$uvBin = Join-Path $env:USERPROFILE '.local\bin'
$uv = (Get-Command uv.exe -ErrorAction SilentlyContinue | Select-Object -First 1).Source
if (-not $uv -and (Test-Path (Join-Path $uvBin 'uv.exe'))) { $uv = Join-Path $uvBin 'uv.exe' }
$rows = Doctor
$needPy = -not (Has $rows 'Python'); $needMd = -not (Has $rows 'uv / MarkItDown')
if (($needPy -or $needMd) -and -not $SkipOptional -and -not $uv) {
  if (Ask 'Instalar o uv (astral.sh, gerenciador de Python, fica em %USERPROFILE%\.local\bin)?') {
    $r = Run 'powershell.exe' @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', 'irm https://astral.sh/uv/install.ps1 | iex') -Quiet
    if (Test-Path (Join-Path $uvBin 'uv.exe')) { $uv = Join-Path $uvBin 'uv.exe'; Ok "uv instalado: $uv" } else { Warn "uv não instalou: $($r.out)" }
  }
}
if ($uv) {
  if ($needPy) {
    Info 'instalando Python 3.12 pelo uv (na conta do usuário)'
    $null = Run $uv @('python', 'install', '3.12') -Quiet
    $py = (Run $uv @('python', 'find', '3.12') -Quiet).out.Trim()
    if ($py -and (Test-Path $py)) { $env:OUTLOOK_WEB_MCP_PYTHON = $py; $envs['OUTLOOK_WEB_MCP_PYTHON'] = $py; Ok "Python: $py" } else { Warn 'Python não instalou: planilhas Excel ficam indisponíveis' }
  }
  $uvx = Join-Path (Split-Path $uv) 'uvx.exe'
  if (Test-Path $uvx) {
    Info 'preparando o MarkItDown (baixa uma vez; pode levar 1-2 minutos)'
    $r = Run $uvx @('--python', '3.12', '--from', 'markitdown[docx,xlsx,xls,pptx,outlook]', 'markitdown', '--help') -Quiet
    if ($r.code -eq 0) { Ok 'MarkItDown pronto' } else { Warn 'MarkItDown não ficou pronto agora; será baixado no primeiro uso' }
  }
} elseif ($needPy -or $needMd) { Warn 'sem uv: planilhas Excel e leitura de Word/Excel/PowerPoint ficam indisponíveis (rode de novo sem -SkipOptional para instalar)' }
else { Ok 'Python e MarkItDown já disponíveis' }

# ---------------------------------------------------------------- 6. agentes (Claude Code / Codex) + registro do MCP
Step 'Agentes: Claude Code e Codex'
function Find-Claude {
  $c = (Get-Command claude.exe, claude.cmd -ErrorAction SilentlyContinue | Select-Object -First 1).Source
  if (-not $c -and (Test-Path (Join-Path $uvBin 'claude.exe'))) { $c = Join-Path $uvBin 'claude.exe' }
  $c
}
function Find-Codex {
  $c = (Get-Command codex.exe, codex.cmd -ErrorAction SilentlyContinue | Select-Object -First 1).Source
  foreach ($p in @((Join-Path $env:LOCALAPPDATA 'Programs\OpenAI\Codex\bin\codex.exe'), (Join-Path $env:APPDATA 'npm\codex.cmd'))) {
    if (-not $c -and (Test-Path $p)) { $c = $p }
  }
  $c
}
$claude = Find-Claude
$codex = Find-Codex
$wantClaude = ($Agent -in @('claude', 'all')) -or ($Agent -eq 'auto' -and ($claude -or -not $codex))
$wantCodex = ($Agent -in @('codex', 'all')) -or ($Agent -eq 'auto' -and $codex)
if ($claude) { Info "Claude Code: $claude" }
if ($codex) { Info "Codex: $codex" }
if ($wantClaude -and -not $claude -and -not $NoRegister) {
  if (Ask 'Claude Code não encontrado. Instalar agora (instalador oficial claude.ai/install.ps1)?') {
    $null = Run 'powershell.exe' @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', 'irm https://claude.ai/install.ps1 | iex')
    $claude = Find-Claude
  }
}
if ($wantCodex -and -not $codex -and -not $NoRegister) {
  Warn 'Codex não encontrado. Instale o Codex (app Codex para Windows ou: npm install -g @openai/codex) e rode de novo: Atualizar-ou-reparar.cmd -Agent codex'
}
$pairOut = (Run $node @($Index, '--pair') -Quiet).out
$port = [regex]::Match($pairOut, 'Porta:\s*(\d+)').Groups[1].Value
$token = [regex]::Match($pairOut, 'Token:\s*(\S+)').Groups[1].Value
if (-not $token) { throw "não consegui gerar o token de pareamento: $pairOut" }

# Codex: `codex mcp add` grava em ~/.codex/config.toml (ou $env:CODEX_HOME); depois acrescentamos os tempos limite, porque
# o padrão do Codex (10 s para iniciar, 60 s por ferramenta) é curto para sincronizar milhares de e-mails ou gerar relatórios.
function Register-Codex($exe) {
  $null = Run $exe @('mcp', 'remove', 'outlook-web') -Quiet
  $argv = @('mcp', 'add', 'outlook-web')
  foreach ($k in $envs.Keys) { $argv += @('--env', "$k=$($envs[$k])") }
  $argv += @('--', $node, $Index)
  $r = Run $exe $argv -Quiet
  if ($r.code -ne 0) { Warn "codex mcp add falhou: $($r.out)"; return $false }
  $codexHome = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE '.codex' }
  $cfgFile = Join-Path $codexHome 'config.toml'
  if (Test-Path $cfgFile) {
    $orig = [IO.File]::ReadAllText($cfgFile)
    $lines = [Collections.Generic.List[string]]($orig -split "`r?`n")
    $i = -1
    for ($j = 0; $j -lt $lines.Count; $j++) { if ($lines[$j].Trim() -match '^\[mcp_servers\.("?)outlook-web\1\]$') { $i = $j; break } }
    if ($i -ge 0) {
      $lines.InsertRange($i + 1, [string[]]@('startup_timeout_sec = 30', 'tool_timeout_sec = 1800'))
      [IO.File]::WriteAllText($cfgFile, ($lines -join "`n"), (New-Object Text.UTF8Encoding($false)))
      if ((Run $exe @('mcp', 'get', 'outlook-web', '--json') -Quiet).code -ne 0) {
        [IO.File]::WriteAllText($cfgFile, $orig, (New-Object Text.UTF8Encoding($false)))
        Warn 'o Codex não aceitou os tempos limite; registro mantido com os padrões do Codex'
      }
    } else { Warn "não achei [mcp_servers.outlook-web] em $cfgFile para ajustar os tempos limite" }
  }
  return $true
}

# Skills do servidor (server\skills\<nome>\SKILL.md) copiadas para a pasta de skills do agente. O servidor também as
# entrega pelo MCP (prompt; e pela extensão Skills com --skills), mas o padrão fica no protocolo de 2025 por causa dos
# avisos (channel), então a cópia local garante que o agente as veja. Um marcador identifica as nossas (o desinstalador
# só apaga essas).
function Install-Skills($root) {
  $src = Join-Path $InstallDir 'server\skills'
  if (-not (Test-Path $src)) { return }
  foreach ($d in Get-ChildItem -Directory $src) {
    if (-not (Test-Path (Join-Path $d.FullName 'SKILL.md'))) { continue }
    $to = Join-Path $root $d.Name
    if ((Test-Path $to) -and -not (Test-Path (Join-Path $to '.outlook-web-mcp'))) { Warn "skill '$($d.Name)' já existe em $root e não é deste MCP: mantida"; continue }
    if (Test-Path $to) { Remove-Item -Recurse -Force $to }
    New-Item -ItemType Directory -Force $root | Out-Null
    Copy-Item -Recurse $d.FullName $to
    Set-Content -Encoding ASCII (Join-Path $to '.outlook-web-mcp') 'instalado pelo Outlook Web MCP'
    Ok "skill '$($d.Name)' instalada em $root"
  }
}

$registered = @()
if ($NoRegister) { Info 'registro nos agentes pulado (-NoRegister)' }
else {
  if ($wantClaude) {
    if (-not $claude) { Warn 'Claude Code não instalado. Depois de instalar, rode de novo este instalador (Atualizar-ou-reparar.cmd).' }
    else {
      $null = Run $claude @('mcp', 'remove', 'outlook-web', '--scope', 'user') -Quiet
      $argv = @('mcp', 'add', 'outlook-web', '--scope', 'user')
      foreach ($k in $envs.Keys) { $argv += @('-e', "$k=$($envs[$k])") }
      # --protocol=2026-07-28: o Claude Code guarda "só fala o protocolo antigo" por linha de comando; um argumento novo
      # faz ele testar de novo o protocolo 2026-07-28 em quem atualiza da linha 0.15 (o servidor ignora o argumento)
      $argv += @('--', $node, $Index, '--protocol=2026-07-28')
      $r = Run $claude $argv -Quiet
      if ($r.code -ne 0) { throw "claude mcp add falhou: $($r.out)" }
      Ok "MCP 'outlook-web' registrado no Claude Code, para o usuário ($claude)"
      $registered += 'Claude Code'
      Install-Skills (Join-Path $env:USERPROFILE '.claude\skills')
      # protocolo 2026-07-28 não tem channel: hook que traz os avisos pendentes a cada mensagem (reserva do outlook_wait_events)
      $hk = @((Join-Path $InstallDir 'tools\claude-hook.mjs'), 'install', '--node', $node)
      if ($AlertsBackgroundMs -gt 0) { $hk += @('--background-ms', "$AlertsBackgroundMs") }
      $r = Run $node $hk -Quiet
      if ($r.code -eq 0) { Ok 'hook de avisos ligado no Claude Code (~/.claude/settings.json)' } else { Warn "hook de avisos não ligado: $($r.out)" }
    }
  }
  if ($wantCodex -and $codex) {
    if (Register-Codex $codex) {
      Ok "MCP 'outlook-web' registrado no Codex ($codex)"; $registered += 'Codex'
      Install-Skills (Join-Path $(if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $env:USERPROFILE '.codex' }) 'skills')
    }
  }
  if (-not $registered) { Warn 'nenhum agente registrado: instale o Claude Code ou o Codex e rode Atualizar-ou-reparar.cmd' }
}

# ---------------------------------------------------------------- 7. extensão
Step 'Conexão com o Outlook (extensão ou navegador)'
$extDir = Join-Path $InstallDir 'extension'
$browser = @(
  (Join-Path ${env:ProgramFiles(x86)} 'Microsoft\Edge\Application\msedge.exe'),
  (Join-Path $env:ProgramFiles 'Microsoft\Edge\Application\msedge.exe'),
  (Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'),
  (Join-Path $env:LOCALAPPDATA 'Google\Chrome\Application\chrome.exe')
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
$isEdge = $browser -like '*msedge.exe'
if ($Mode) { $null = Run $node @($Index, '--mode', $Mode) -Quiet }
$byBrowser = (Run $node @($Index, '--mode') -Quiet).out -match 'navegador'
$extPage = if ($isEdge) { 'edge://extensions' } else { 'chrome://extensions' }
if ($byBrowser) {
  Info 'modo navegador (padrão): o MCP usa um Edge oculto, com um perfil só dele. Não há extensão para carregar.'
  if ($NoBrowser) { Info 'login pulado (-NoBrowser)' }
  else {
    Info 'abrindo o Outlook para você entrar com a conta Microsoft 365 (se já entrou antes, a janela fecha em segundos)'
    if ((Run $node @($Index, '--login')).code -ne 0) {
      Warn 'login não concluído. Tente de novo (Atualizar-ou-reparar.cmd) ou peça ao agente: "abra o login do outlook". Se a empresa bloquear este modo: Atualizar-ou-reparar.cmd -Mode extensao'
    }
  }
  if ($upgrade) { Info "a extensão não é usada neste modo: pode removê-la em $extPage (para continuar com ela: -Mode extensao)" }
}
elseif ($NoBrowser) { Info "pulado (-NoBrowser). Pasta da extensão: $extDir" }
else {
  $loaded = $false
  if ($upgrade) { $loaded = -not (Ask 'É a primeira vez que você carrega a extensão neste navegador? (responda n se ela já aparece em extensões)') }
  if ($loaded) {
    Info "Atualização: em $extPage clique no (recarregar) da extensão 'Outlook Web MCP'. O token continua o mesmo."
    Read-Host '   Enter depois de recarregar' | Out-Null
  } else {
    try { Set-Clipboard -Value $extDir } catch { }
    Write-Host ''
    Write-Host "   1. Abra $extPage (vou tentar abrir agora; se não abrir, digite o endereço na barra)." -ForegroundColor White
    Write-Host '   2. Ligue o "Modo de desenvolvedor" (chave no canto da página).' -ForegroundColor White
    Write-Host '   3. Clique em "Carregar sem pacote" / "Load unpacked" e escolha a pasta:' -ForegroundColor White
    Write-Host "         $extDir   (já está na área de transferência: Ctrl+V na barra de endereço da janela)" -ForegroundColor Yellow
    Write-Host '      A extensão "Outlook Web MCP" deve aparecer com o ID pjfopfpmdjhagemebnkhfpfojehhenjf.' -ForegroundColor White
    if ($browser) { try { Start-Process $browser $extPage } catch { } }
    Read-Host '   Enter depois de carregar a extensão' | Out-Null
    try { Set-Clipboard -Value $token } catch { }
    Write-Host ''
    Write-Host '   4. Clique no ícone de quebra-cabeça da barra do navegador, fixe "Outlook Web MCP" e clique nele.' -ForegroundColor White
    Write-Host "   5. Porta: $port  |  Token: já está na área de transferência (Ctrl+V)  ->  'Salvar e conectar'." -ForegroundColor White
    Read-Host '   Enter depois de salvar o token' | Out-Null
  }
  if ($browser) {
    Info 'abrindo o Outlook na Web: entre com a conta Microsoft 365 e deixe a aba aberta'
    try { Start-Process $browser 'https://outlook.cloud.microsoft/mail/' } catch { }
  }
}

# ---------------------------------------------------------------- 8. conferência
Step 'Conferência final'
$null = Run $node @($Index, '--doctor')
Write-Host ''
Write-Host "Pronto. Outlook Web MCP $version instalado em $InstallDir" -ForegroundColor Green
if ($registered -contains 'Claude Code') { Write-Host '  * Claude Code: abra (comando: claude), digite /mcp e confira "outlook-web: connected".' }
if ($registered -contains 'Codex') { Write-Host '  * Codex: abra (comando: codex), digite /mcp e confira que "outlook-web" lista as ferramentas outlook_*.' }
if ($byBrowser) { Write-Host '  * Peça: "mostre o outlook_status".' }
else { Write-Host '  * Peça: "mostre o outlook_status". A extensão conecta em até 30 s depois que o agente abre.' }
Write-Host "  * Para atualizar: rode Instalar.cmd do pacote novo (ou $InstallDir\Atualizar-ou-reparar.cmd)."
Write-Host "  * Para remover: $InstallDir\Desinstalar.cmd"
