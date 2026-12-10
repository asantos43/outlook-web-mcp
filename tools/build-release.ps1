# Gera o pacote de instalação: dist\outlook-web-mcp-<versão>.zip (a partir do último commit; nada fora do git entra,
# então a chave privada extension-key.pem, config.json e tokens nunca vão no pacote).
# Uso: powershell -ExecutionPolicy Bypass -File tools\build-release.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$ver = (Get-Content server\package.json -Raw | ConvertFrom-Json).version
$dirty = git status --porcelain -- Instalar.cmd installer server/src server/skills server/plugins server/package.json server/package-lock.json extension tools docs README.md
if ($dirty) { Write-Warning "há mudanças sem commit (não entram no pacote):`n$($dirty -join "`n")" }
New-Item -ItemType Directory -Force dist | Out-Null
$out = "dist\outlook-web-mcp-$ver.zip"
git archive --format zip -o $out --prefix "outlook-web-mcp-$ver/" HEAD Instalar.cmd installer server/src server/skills server/plugins server/package.json server/package-lock.json extension tools docs README.md CHANGELOG.md LICENSE
if ($LASTEXITCODE) { throw 'git archive falhou' }
$h = (Get-FileHash $out -Algorithm SHA256).Hash
Write-Host "Pacote: $out  ($([math]::Round((Get-Item $out).Length / 1KB)) KB)  SHA-256 $h"
