# Launch the local Canvas MCP server with a per-Windows-user encrypted token.
$ErrorActionPreference = 'Stop'
$canvasRoot = Join-Path $env:LOCALAPPDATA 'CanvasOneNoteBridge\canvas'
$tokenFile = Join-Path $canvasRoot 'canvas-token.xml'
$baseUrlFile = Join-Path $canvasRoot 'canvas-base-url.txt'
$server = Join-Path $canvasRoot 'node_modules\.bin\canvas-lms-mcp.cmd'

if (-not (Test-Path -LiteralPath $tokenFile) -or -not (Test-Path -LiteralPath $baseUrlFile)) {
    [Console]::Error.WriteLine('Canvas is not configured. Clone the repository and run setup.ps1 first.')
    exit 1
}

$baseUrl = (Get-Content -LiteralPath $baseUrlFile -Raw).Trim().TrimEnd('/')
$secureToken = Import-Clixml -LiteralPath $tokenFile
$tokenPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secureToken)
$plainToken = $null
$serverExitCode = 1
try {
    $plainToken = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($tokenPointer)
    $env:CANVAS_API_TOKEN = $plainToken
    $env:CANVAS_BASE_URL = $baseUrl
    $env:CANVAS_ROLE = 'student'
    $env:CANVAS_TOOLSETS = 'core,student,communication,quizzes'
    $env:CANVAS_ENABLE_ASSIGNMENT_SUBMISSION = 'true'
    $env:CANVAS_DESTRUCTIVE_TOOLS = 'block'
    Remove-Item Env:CANVAS_READ_ONLY -ErrorAction SilentlyContinue
    & $server --base-url $baseUrl --role student --toolsets 'core,student,communication,quizzes' --enable-assignment-submission --destructive-tools=block
    $serverExitCode = $LASTEXITCODE
} finally {
    if ($tokenPointer -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($tokenPointer) }
    Remove-Item Env:CANVAS_API_TOKEN -ErrorAction SilentlyContinue
    $plainToken = $null
    $secureToken.Dispose()
}
exit $serverExitCode
