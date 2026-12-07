$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$server = Join-Path $root 'server.ps1'
$canvasServer = Join-Path $root 'canvas-mcp.ps1'
$localRoot = Join-Path $env:LOCALAPPDATA 'CanvasOneNoteBridge'
$canvasRoot = Join-Path $localRoot 'canvas'
$tokenFile = Join-Path $canvasRoot 'canvas-token.xml'
$baseUrlFile = Join-Path $canvasRoot 'canvas-base-url.txt'
$packageVersion = '2.11.1'

$python = Get-Command py -ErrorAction SilentlyContinue
$pythonPrefix = @('-3')
if ($null -eq $python) {
    $python = Get-Command python -ErrorAction SilentlyContinue
    $pythonPrefix = @()
}
if ($null -eq $python) {
    throw 'Python 3 is required for PDF text extraction. Install Python 3, then run setup.ps1 again.'
}

$node = Get-Command node -ErrorAction SilentlyContinue
$npm = Get-Command npm -ErrorAction SilentlyContinue
if ($null -eq $node -or $null -eq $npm) {
    throw 'Node.js (which includes npm) is required for Canvas. Install the current Node.js LTS release, then run setup.ps1 again.'
}

$codex = Get-Command codex -ErrorAction SilentlyContinue
$claude = Get-Command claude -ErrorAction SilentlyContinue
if ($null -eq $codex -and $null -eq $claude) {
    throw 'Install Codex CLI and/or Claude Code CLI, make sure the command is on PATH, and run setup.ps1 again.'
}

& $python.Source @pythonPrefix -c 'import pypdf' *> $null
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Installing the PDF text-reading dependency (pypdf)...'
    & $python.Source @pythonPrefix -m pip install --user pypdf
    if ($LASTEXITCODE -ne 0) { throw 'Could not install pypdf. Install it with: py -3 -m pip install --user pypdf' }
}

$baseUrlInput = Read-Host 'Canvas base URL (for example, https://school.instructure.com)'
if ([string]::IsNullOrWhiteSpace($baseUrlInput)) { throw 'A Canvas base URL is required.' }
$baseUrl = $baseUrlInput.Trim().TrimEnd('/')
try { $baseUri = [Uri]$baseUrl } catch { throw 'The Canvas base URL is not a valid URL.' }
if ($baseUri.Scheme -ne 'https' -or $baseUri.AbsolutePath -notin @('', '/')) {
    throw 'Enter the Canvas site root using HTTPS, for example https://school.instructure.com.'
}

$secureToken = Read-Host 'Canvas personal access token (input is hidden)' -AsSecureString
if ($secureToken.Length -eq 0) { throw 'A Canvas token is required.' }
$tokenPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureToken)
$plainToken = $null
try {
    $plainToken = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($tokenPointer)
    $headers = @{ Authorization = "Bearer $plainToken" }
    $profile = Invoke-RestMethod -Method Get -Uri "$baseUrl/api/v1/users/self" -Headers $headers -TimeoutSec 30
    if (-not $profile.id) { throw 'Canvas did not return a user profile. Check the URL and token.' }
    Write-Host "Canvas token verified for $($profile.name)."
} catch {
    throw "Canvas token verification failed. Check the Canvas URL and token. Details: $($_.Exception.Message)"
} finally {
    if ($tokenPointer -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($tokenPointer) }
    $plainToken = $null
}

New-Item -ItemType Directory -Path $canvasRoot -Force | Out-Null
$secureToken | Export-Clixml -LiteralPath $tokenFile
Set-Content -LiteralPath $baseUrlFile -Value $baseUrl -NoNewline -Encoding UTF8
$secureToken.Dispose()

Write-Host "Installing Canvas MCP server version $packageVersion..."
& $npm.Source install --prefix $canvasRoot --no-save --ignore-scripts --no-audit --no-fund "canvas-lms-mcp@$packageVersion"
if ($LASTEXITCODE -ne 0) { throw 'Canvas MCP installation failed. Check your internet connection and rerun setup.ps1.' }

if ($null -ne $codex) {
    & $codex.Source mcp remove onenote-local 2>$null | Out-Null
    & $codex.Source mcp add onenote-local -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File $server
    if ($LASTEXITCODE -ne 0) { throw 'Could not register the OneNote bridge with Codex.' }
    & $codex.Source mcp remove canvas-lms 2>$null | Out-Null
    & $codex.Source mcp add canvas-lms -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File $canvasServer
    if ($LASTEXITCODE -ne 0) { throw 'Could not register the Canvas server with Codex.' }
    Write-Host 'Connected Codex to both local servers.'
} else {
    Write-Host 'Codex CLI not found; skipping Codex setup.'
}

if ($null -ne $claude) {
    & $claude.Source mcp remove onenote-local --scope user 2>$null | Out-Null
    & $claude.Source mcp add --scope user onenote-local -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File $server
    if ($LASTEXITCODE -ne 0) { throw 'Could not register the OneNote bridge with Claude Code.' }
    & $claude.Source mcp remove canvas-lms --scope user 2>$null | Out-Null
    & $claude.Source mcp add --scope user canvas-lms -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File $canvasServer
    if ($LASTEXITCODE -ne 0) { throw 'Could not register the Canvas server with Claude Code.' }
    Write-Host 'Connected Claude Code to both local servers.'
} else {
    Write-Host 'Claude Code CLI not found; skipping Claude Code setup.'
}

Write-Host ''
Write-Host 'Setup complete. Restart Codex and Claude Code (or reconnect canvas-lms in Claude Code /mcp) to load the tools.'
