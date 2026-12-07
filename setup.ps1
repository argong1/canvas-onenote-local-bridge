$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$server = Join-Path $root 'server.ps1'
$pythonLauncher = Get-Command py -ErrorAction SilentlyContinue
$python = $pythonLauncher
$pythonPrefix = @('-3')
if ($null -eq $python) {
    $python = Get-Command python -ErrorAction SilentlyContinue
    $pythonPrefix = @()
}
if ($null -eq $python) {
    throw 'Python 3 is required for PDF text extraction. Install Python 3, then run setup.ps1 again.'
}

& $python.Source @pythonPrefix -c 'import pypdf' *> $null
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Installing the PDF text reader (pypdf)...'
    & $python.Source @pythonPrefix -m pip install --user pypdf
    if ($LASTEXITCODE -ne 0) { throw 'Could not install pypdf. Install it with: py -3 -m pip install --user pypdf' }
}

$codex = Get-Command codex -ErrorAction SilentlyContinue
$claude = Get-Command claude -ErrorAction SilentlyContinue
if ($null -eq $codex -and $null -eq $claude) {
    throw 'Install Codex CLI and/or Claude Code CLI, make sure the command is on PATH, and run setup.ps1 again.'
}

if ($null -ne $codex) {
    # This fixed server name belongs to this bridge; replacing it makes setup repeatable.
    & $codex.Source mcp remove onenote-local 2>$null | Out-Null
    & $codex.Source mcp add onenote-local -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File $server
    if ($LASTEXITCODE -ne 0) { throw 'Could not register the bridge with Codex.' }
    Write-Host 'Connected Codex to the local OneNote bridge.'
} else {
    Write-Host 'Codex CLI not found; skipping Codex setup.'
}

if ($null -ne $claude) {
    & $claude.Source mcp remove onenote-local --scope user 2>$null | Out-Null
    & $claude.Source mcp add --scope user onenote-local -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File $server
    if ($LASTEXITCODE -ne 0) { throw 'Could not register the bridge with Claude Code.' }
    Write-Host 'Connected Claude Code to the local OneNote bridge.'
} else {
    Write-Host 'Claude Code CLI not found; skipping Claude Code setup.'
}

Write-Host ''
Write-Host 'Setup complete. Restart Codex or Claude Code (or reconnect the server in /mcp) to load its tools.'

