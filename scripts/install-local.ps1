# Builds and installs agy-doc-viewer into ~/.gemini/config/plugins/agy-doc-viewer/
$ErrorActionPreference = 'Stop'

$RepoRoot = Split-Path -Parent $PSScriptRoot
$PluginDir = Join-Path $HOME '.gemini\config\plugins\agy-doc-viewer'

Write-Host '[agy-doc-viewer] Building UI and MCP server...' -ForegroundColor Cyan
Push-Location $RepoRoot
try {
  npm run build
  if ($LASTEXITCODE -ne 0) {
    throw "Build failed with exit code $LASTEXITCODE"
  }
} finally {
  Pop-Location
}

Write-Host "[agy-doc-viewer] Deploying plugin bundle to $PluginDir ..." -ForegroundColor Cyan
New-Item -ItemType Directory -Force -Path (Join-Path $PluginDir 'dist\server') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $PluginDir 'dist\ui') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $PluginDir 'assets') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $PluginDir 'skills') | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $PluginDir 'rules') | Out-Null

# Overwrite files in-place so live updates succeed on Windows even when
# Antigravity holds the plugin directory open as the MCP server CWD.
Copy-Item -Force (Join-Path $RepoRoot 'plugin.json') (Join-Path $PluginDir 'plugin.json')
Copy-Item -Force (Join-Path $RepoRoot 'mcp_config.json') (Join-Path $PluginDir 'mcp_config.json')
Copy-Item -Recurse -Force (Join-Path $RepoRoot 'assets\*') (Join-Path $PluginDir 'assets')
Copy-Item -Recurse -Force (Join-Path $RepoRoot 'skills\*') (Join-Path $PluginDir 'skills')
Copy-Item -Recurse -Force (Join-Path $RepoRoot 'rules\*') (Join-Path $PluginDir 'rules')
Copy-Item -Force (Join-Path $RepoRoot 'dist\server\index.cjs') (Join-Path $PluginDir 'dist\server\index.cjs')
Copy-Item -Force (Join-Path $RepoRoot 'dist\ui\index.html') (Join-Path $PluginDir 'dist\ui\index.html')

if ($env:ANTIGRAVITY_CSRF_TOKEN) {
  $addr = if ($env:ANTIGRAVITY_LS_ADDRESS) { $env:ANTIGRAVITY_LS_ADDRESS } else { 'localhost:5387' }
  try {
    Invoke-RestMethod -Method Post `
      -Uri "http://$addr/exa.language_server_pb.LanguageServerService/RefreshMcpServers" `
      -Headers @{ 'x-codeium-csrf-token' = $env:ANTIGRAVITY_CSRF_TOKEN } `
      -ContentType 'application/json' `
      -Body '{"serverName":"agy-doc-viewer_agy-doc-viewer"}' `
      -ErrorAction Stop | Out-Null
    Write-Host '[agy-doc-viewer] Refreshed running MCP server in Antigravity.' -ForegroundColor Green
  } catch {
    Write-Host '[agy-doc-viewer] Note: Refresh MCP servers in Antigravity Settings to reload the running server.' -ForegroundColor Yellow
  }
}

Write-Host '[agy-doc-viewer] Installed successfully!' -ForegroundColor Green
Write-Host "Plugin path: $PluginDir"
