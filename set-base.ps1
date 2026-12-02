param([Parameter(Mandatory=$true)][string]$Base)
# Base example: https://username.github.io/outlook-template-pane
$Base = $Base.TrimEnd('/')
$tpl = Join-Path $PSScriptRoot 'manifest.template.xml'
$out = Join-Path $PSScriptRoot 'manifest.xml'
(Get-Content -LiteralPath $tpl -Raw -Encoding UTF8).Replace('__BASE__', $Base) |
  Set-Content -LiteralPath $out -Encoding UTF8 -NoNewline
Write-Host "manifest.xml generated, base = $Base"
