# Rotina agendada: roda o Claude Code sem interação, no horário marcado, para fazer o que está em um texto do usuário
# (padrão: resumo diário dos e-mails, enviado a ele mesmo).
#
# Um agente sozinho lendo e-mail de terceiros não pode ter poderes: ele recebe só as ferramentas de leitura e a de enviar
# para o próprio usuário (outlook_send_to_me). Sem arquivos, sem terminal, sem web, sem outros servidores.
#
#   rotina.ps1 -Registrar [-Hora 18:00] [-Dias seg,sex]   cria ou muda a tarefa do Windows (padrão: seg a sex)
#   rotina.ps1 -Pausar | -Retomar | -Estado               pausa, retoma, lista as rotinas em JSON
#   -Para a@x.com,lista@y.com             manda o relatório a esses endereços (até 25; padrão: a conta em uso)
#   rotina.ps1                            roda agora
#   rotina.ps1 -SemEnviar                 roda agora e só grava o relatório no log
#   rotina.ps1 -Remover                   apaga a tarefa
# Pela conversa, o mesmo é feito com a ferramenta outlook_routines (que não escolhe destinatário).
# O texto fica em %USERPROFILE%\.outlook-web-mcp\rotinas\<nome>.md (ou vem de um modelo) e pode ter parâmetros ($foco,
# ${foco:padrão}) cujos valores ficam em <nome>.json; pela conversa, outlook_routines grava o texto e os valores.
param(
  [ValidatePattern('^[a-z0-9-]+$')][string]$Nome = 'resumo-diario',
  [switch]$Registrar,
  [ValidatePattern('^([01]\d|2[0-3]):[0-5]\d$')][string]$Hora = '18:00',
  [string]$Dias = 'seg,ter,qua,qui,sex',
  [switch]$SoParaMim,
  [switch]$Estado,
  [switch]$Pausar,
  [switch]$Retomar,
  [switch]$EmSegundoPlano,
  [switch]$Remover,
  [switch]$SemEnviar,
  [string]$Para,
  [ValidatePattern('^[a-z0-9][a-z0-9_-]{0,31}$')][string]$Conta,   # conta Microsoft (id cadastrado em config.json); sem ela, o modo de uma conta só
  [string]$Modelo = 'sonnet'
)
$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding $false
$OutputEncoding = $utf8
try { [Console]::OutputEncoding = $utf8 } catch { }

$base = Split-Path -Parent $PSScriptRoot
$data = if ($env:OUTLOOK_WEB_MCP_HOME) { $env:OUTLOOK_WEB_MCP_HOME } else { Join-Path $env:USERPROFILE '.outlook-web-mcp' }
$accData = if ($Conta) { Join-Path (Join-Path $data 'accounts') $Conta } else { $data }     # estado da conta
$dir = Join-Path $accData 'rotinas'
$paths = Join-Path $dir "$Nome.json"
$log = Join-Path $dir "$Nome.log"
$task = if ($Conta) { "OutlookWebMCP $Nome@$Conta" } else { "OutlookWebMCP $Nome" }
$index = Join-Path $base 'server\src\index.js'

$week = [ordered]@{ seg = 'Monday'; ter = 'Tuesday'; qua = 'Wednesday'; qui = 'Thursday'; sex = 'Friday'; sab = 'Saturday'; dom = 'Sunday' }
$bit = @{ dom = 1; seg = 2; ter = 4; qua = 8; qui = 16; sex = 32; sab = 64 }

if ($Estado) {
  $list = foreach ($t in @(Get-ScheduledTask -TaskName 'OutlookWebMCP *' -ErrorAction SilentlyContinue)) {
    $next = ($t | Get-ScheduledTaskInfo).NextRunTime
    $tr = $t.Triggers[0]
    $full = $t.TaskName.Substring('OutlookWebMCP '.Length)
    $acc = $null
    if ($full -match '^(.+)@([a-z0-9][a-z0-9_-]*)$') { $full = $Matches[1]; $acc = $Matches[2] }
    [ordered]@{
      nome = $full
      conta = $acc
      estado = "$($t.State)"
      hora = ([string]$tr.StartBoundary).Substring(11, 5)
      dias = @($week.Keys | Where-Object { $tr.DaysOfWeek -band $bit[$_] })
      proxima = $(if ($next) { $next.ToString('yyyy-MM-dd HH:mm') })
    }
  }
  ConvertTo-Json -InputObject @($list) -Depth 4 -Compress
  return
}
if ($Pausar -or $Retomar) {
  if ($Pausar) { Disable-ScheduledTask -TaskName $task | Out-Null } else { Enable-ScheduledTask -TaskName $task | Out-Null }
  Write-Host "Tarefa '$task' $(if ($Pausar) { 'pausada' } else { 'retomada' })."
  return
}
if ($Remover) {
  Unregister-ScheduledTask -TaskName $task -Confirm:$false
  Write-Host "Tarefa '$task' removida."
  return
}
New-Item -ItemType Directory -Force $dir | Out-Null

function Find-Exe([string]$name, [string[]]$extra) {
  foreach ($p in $extra) { if ($p -and (Test-Path $p)) { return $p } }
  $c = Get-Command $name -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($c) { return $c.Source }
  return $null
}
$saved = if (Test-Path $paths) { Get-Content $paths -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }     # UTF-8: o servidor grava acentos nos valores
$node = Find-Exe 'node.exe' @((Join-Path $base 'node\node.exe'), $saved.node)
$claude = Find-Exe 'claude.exe' @($saved.claude, (Join-Path $env:USERPROFILE '.local\bin\claude.exe'))
if (-not $node) { throw 'não achei o Node.js' }
if (-not $claude) { throw 'não achei o Claude Code (a rotina agendada usa o claude)' }

# O texto da rotina (próprio ou do modelo, com os parâmetros preenchidos) vem do mesmo código que o servidor usa.
function Get-RoutineText {
  $r = & $node (Join-Path $base 'server\src\routine-text.js') $Nome $dir (Join-Path $PSScriptRoot 'rotinas')
  $msg = (@($r) | ForEach-Object { "$_" }) -join "`n"
  if ($LASTEXITCODE -ne 0) { throw $msg }
  return $msg
}

$to = if ($SoParaMim) { '' } elseif ($PSBoundParameters.ContainsKey('Para')) { $Para.Trim() } else { [string]$saved.para }
if ($to) {
  $list = @($to -split '[,;\s]+' | Where-Object { $_ } | ForEach-Object { $_.ToLower() } | Select-Object -Unique)
  foreach ($x in $list) { if ($x -notmatch '^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$') { throw "-Para precisa ser um ou mais endereços de e-mail, separados por vírgula: $x" } }
  if ($list.Count -gt 25) { throw '-Para aceita até 25 endereços: use uma lista de distribuição' }
  $to = $list -join ','
}

if ($Registrar) {
  $null = Get-RoutineText     # recusa já aqui uma rotina sem texto ou com parâmetro sem valor
  $meta = [ordered]@{ node = $node; claude = $claude; para = $to }
  if ($saved.modelo) { $meta.modelo = $saved.modelo }                 # modelo e parametros são do servidor: ficam como estão
  if ($saved.parametros) { $meta.parametros = $saved.parametros }
  $meta | ConvertTo-Json -Depth 4 | Set-Content $paths -Encoding UTF8
  $arg = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Nome $Nome$(if ($Conta) { " -Conta $Conta" })"
  $action = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument $arg -WorkingDirectory $dir
  $days = foreach ($d in ($Dias -split '[,\s]+' | Where-Object { $_ })) {
    if (-not $week.Contains($d.ToLower())) { throw "dia desconhecido: $d (use seg,ter,qua,qui,sex,sab,dom)" }
    $week[$d.ToLower()]
  }
  $was = Get-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue
  $trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $days -At $Hora
  $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -MultipleInstances IgnoreNew
  Register-ScheduledTask -TaskName $task -Action $action -Trigger $trigger -Settings $settings -Force `
    -Description 'Outlook Web MCP: rotina agendada do usuário' | Out-Null
  if ($was -and "$($was.State)" -eq 'Disabled') { Disable-ScheduledTask -TaskName $task | Out-Null }   # mudar o horário não retoma
  Write-Host "Tarefa '$task' agendada: $Dias às $Hora. Destino: $(if ($to) { $to -replace ',', ', ' } else { 'a própria conta' })."
  return
}

if ($EmSegundoPlano) {     # relança escondido e volta já: a execução continua mesmo se quem chamou fechar
  $again = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Nome $Nome -Modelo $Modelo$(if ($Conta) { " -Conta $Conta" })"
  if ($SemEnviar) { $again += ' -SemEnviar' }
  Start-Process powershell.exe -WindowStyle Hidden -ArgumentList $again
  return
}

# ---------------- execução
$marker = Join-Path $dir "$Nome.sem-enviar"     # permite testar a própria tarefa agendada sem mandar e-mail
if (Test-Path $marker) { $SemEnviar = $true; Remove-Item $marker -Force }

$tools = @('outlook_list_mailboxes', 'outlook_threads', 'outlook_thread', 'outlook_search', 'outlook_get_message', 'outlook_result', 'outlook_calendar',
  'outlook_save_attachments', 'outlook_read_attachment')
if (-not $SemEnviar) { $tools += 'outlook_send_to_me' }
$allowed = ($tools | ForEach-Object { "mcp__outlook-web__$_" }) -join ','

$mcp = Join-Path $dir "$Nome$(if ($SemEnviar) { '.teste' }).mcp.json"     # um teste não mexe na configuração do envio
$serverEnv = @{ OUTLOOK_WEB_MCP_NO_CHORES = '1'; OUTLOOK_WEB_MCP_TOOLS = ($tools -join ',') }
if ($Conta) { $serverEnv.OUTLOOK_WEB_MCP_ACCOUNT = $Conta }     # a sessão da rotina só enxerga a própria conta
if ($to) { $serverEnv.OUTLOOK_WEB_MCP_REPORT_TO = $to }
$server = @{ command = $node; args = @($index); env = $serverEnv }
[IO.File]::WriteAllText($mcp, (@{ mcpServers = @{ 'outlook-web' = $server } } | ConvertTo-Json -Depth 6), $utf8)

$prompt = "Agora: $((Get-Date).ToString('dddd, dd/MM/yyyy HH:mm', [Globalization.CultureInfo]'pt-BR')).`n`n" + (Get-RoutineText)
if ($SemEnviar) { $prompt += "`n`nTESTE: não há ferramenta de envio. Em vez de enviar, escreva o relatório completo na resposta." }

$sentLog = Join-Path $accData 'sent.jsonl'
$before = if (Test-Path $sentLog) { @(Get-Content $sentLog).Count } else { 0 }
$running = Join-Path $dir "$Nome.rodando"
[IO.File]::WriteAllText($running, $(if ($SemEnviar) { 'teste' } else { 'envio' }), $utf8)
$ErrorActionPreference = 'Continue'
$env:ENABLE_TOOL_SEARCH = 'false'
Set-Location $dir
$out = $prompt | & $claude -p --model $Modelo --strict-mcp-config --mcp-config $mcp --setting-sources= --tools= `
  --permission-mode dontAsk --allowedTools $allowed --disable-slash-commands --no-session-persistence 2>&1 | Out-String
$code = $LASTEXITCODE

$new = if (Test-Path $sentLog) { @(Get-Content $sentLog -Encoding UTF8 | Select-Object -Skip $before) } else { @() }
$ok = if ($SemEnviar) { $code -eq 0 } else { [bool]($new | Where-Object { $_ -match '"to_self":true' -and $_ -match '"confirmed":true' }) }
$entry = "=== $((Get-Date).ToString('yyyy-MM-dd HH:mm')) | saída $code | $(if ($ok) { 'ok' } else { 'FALHOU' })$(if ($SemEnviar) { ' | sem enviar' })`r`n$($out.Trim())`r`n"
$old = if (Test-Path $log) { [IO.File]::ReadAllText($log, $utf8) } else { '' }
$all = $old + $entry
if ($all.Length -gt 200000) { $all = $all.Substring($all.Length - 200000) }
[IO.File]::WriteAllText($log, $all, $utf8)

Remove-Item $running -Force -ErrorAction SilentlyContinue

if (-not $ok) {
  # avisa pela fila de avisos do MCP: o agente aberto conta ao usuário
  $js = "const w = await import(process.argv[1]); const a = await import(process.argv[4]); a.withAccount(process.argv[5] || null, () => w.appendEvent({ type: 'sistema', titulo: 'A rotina agendada ' + process.argv[2] + ' não entregou o relatório', linhas: ['Veja o log: ' + process.argv[3]] }));"
  & $node --input-type=module -e $js ([Uri](Join-Path $base 'server\src\watch.js')).AbsoluteUri $Nome $log ([Uri](Join-Path $base 'server\src\accounts.js')).AbsoluteUri "$Conta" | Out-Null
  exit 1
}
