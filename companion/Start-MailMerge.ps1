# Starts the PDF/email service and the add-in, then shuts both down when the service stops.
# The service stops when its window is closed or after $IdleMinutes without use.
param(
    [ValidateRange(0.1, 1440)][double]$IdleMinutes = 15
)
$ErrorActionPreference = "Stop"

$project = Split-Path $PSScriptRoot -Parent
$service = Join-Path $PSScriptRoot "PdfService\dist\PowerPointMailMerge.PdfService.exe"
# Copies deployed by IT host the add-in elsewhere, so they only need the service.
$runsLocalAddIn = Test-Path (Join-Path $project "node_modules")

function Test-LocalPort([int]$Port) {
    $client = New-Object System.Net.Sockets.TcpClient
    try { $client.Connect("localhost", $Port); return $true }
    catch { return $false }
    finally { $client.Dispose() }
}

function Start-AddIn {
    if (-not $runsLocalAddIn) { return }
    Write-Host "Starting the add-in and PowerPoint..."
    # npm start exits with 0 even when it fails, so its error output has to be checked.
    # cmd does the redirection so that prompts still appear in this window.
    $errorFile = [IO.Path]::GetTempFileName()
    try {
        & cmd.exe /d /c "npm.cmd start 2>`"$errorFile`""
        $exitCode = $LASTEXITCODE
        $errors = [IO.File]::ReadAllText($errorFile)
    }
    finally { Remove-Item $errorFile -Force }
    if ($exitCode -ne 0 -or $errors -match "Unable to start debugging") {
        Write-Host $errors
        if ($errors -match "status code 401") {
            throw "Microsoft 365 rejected the add-in because you are signed out or your sign-in expired. In PowerShell, open $project, run 'npm run signin', then use the shortcut again."
        }
        throw "The add-in could not start. See the messages above."
    }
    if (-not (Test-LocalPort 3000)) { throw "The add-in's web server did not start on port 3000." }
}

function Stop-AddIn {
    if ($runsLocalAddIn) { & npm.cmd stop }
}

function Hide-ThisWindow {
    $native = Add-Type -Name Window -Namespace MailMerge -PassThru -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr window, int command);
'@
    [void]$native::ShowWindow($native::GetConsoleWindow(), 0)
}

$process = $null
$startedHere = $false
try {
    Set-Location $project
    if (Get-Process -Name "PowerPointMailMerge.PdfService" -ErrorAction SilentlyContinue) {
        Write-Host "The PDF service is already running."
        Start-AddIn
        exit 0
    }
    if (-not (Test-Path $service)) { throw "Build the service first with .\companion\Build-PdfService.ps1." }

    Write-Host "Starting the PDF service..."
    $startedHere = $true
    $minutes = $IdleMinutes.ToString([Globalization.CultureInfo]::InvariantCulture)
    $process = Start-Process -FilePath $service -ArgumentList "--idle-minutes", $minutes -WindowStyle Minimized -PassThru
    $deadline = (Get-Date).AddSeconds(15)
    while (-not (Test-LocalPort 49443)) {
        if ($process.HasExited -or (Get-Date) -gt $deadline) {
            throw "The PDF service did not start. See $env:LOCALAPPDATA\PowerPointMailMerge\logs\pdf-service.log."
        }
        Start-Sleep -Milliseconds 300
    }

    Start-AddIn
    Hide-ThisWindow
    $process.WaitForExit()
    Stop-AddIn
}
catch {
    $message = $_.Exception.Message
    if ($startedHere) {
        if ($process -and -not $process.HasExited) { $process.Kill() }
        Stop-AddIn
    }
    Write-Host ""
    Write-Host $message -ForegroundColor Red
    [void](Read-Host "Press Enter to close")
    exit 1
}
