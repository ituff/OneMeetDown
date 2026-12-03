param(
  [switch]$Force
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$srcDir = Join-Path $root 'src'
$manifestPath = Join-Path $srcDir 'manifest.json'
$manifest = Get-Content $manifestPath -Raw | ConvertFrom-Json
$version = $manifest.version

$releasesDir = Join-Path $root 'releases'
New-Item -ItemType Directory -Force -Path $releasesDir | Out-Null
$zipPath = Join-Path $releasesDir "onemeetdown-v$version.zip"

if ((Test-Path $zipPath) -and -not $Force) {
  throw "Release archive already exists: $zipPath. Bump src/manifest.json version or pass -Force."
}
if (Test-Path $zipPath) {
  Remove-Item $zipPath -Force
}

$staging = Join-Path $env:TEMP ("onemeetdown-stage-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $staging | Out-Null

try {
  Copy-Item -Path (Join-Path $srcDir '*') -Destination $staging -Recurse -Force
  Get-ChildItem -Path $staging -Recurse -Force | Where-Object {
    $_.Name -in @('key.pem', '.DS_Store', 'Thumbs.db')
  } | Remove-Item -Force

  Compress-Archive -Path (Join-Path $staging '*') -DestinationPath $zipPath -CompressionLevel Optimal
  Write-Host "Built package: $zipPath" -ForegroundColor Green
} finally {
  if (Test-Path $staging) {
    Remove-Item $staging -Recurse -Force
  }
}
