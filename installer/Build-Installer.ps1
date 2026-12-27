# Builds the add-in, MailMergeSetup.exe, and latest.json, which installed copies read to find updates.
# Needs Inno Setup 6 and the files from Restore-BuildFiles.ps1.
param([string]$Output = (Join-Path (Split-Path $PSScriptRoot -Parent) "release"))
$ErrorActionPreference = "Stop"

$project = Split-Path $PSScriptRoot -Parent
$package = Get-Content (Join-Path $project "package.json") -Raw | ConvertFrom-Json
$repository = $package.repository.url -replace '^git\+', '' -replace '\.git$', ''
$compiler = @("$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe", "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "$env:ProgramFiles\Inno Setup 6\ISCC.exe") |
    Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $compiler) { throw "Inno Setup 6 was not found." }

New-Item -ItemType Directory -Force -Path $Output | Out-Null
$files = Join-Path $Output "files"
if (Test-Path $files) { Remove-Item $files -Recurse -Force }
& (Join-Path $project "desktop\Build-DesktopAddIn.ps1") -Output $files
& node (Join-Path $PSScriptRoot "third-party-notices.js")
if ($LASTEXITCODE -ne 0) { throw "The third-party notices could not be written." }

& $compiler /Qp "/DAppVersion=$($package.version)" "/DRepository=$repository" "/DFiles=$files" "/O$Output" (Join-Path $PSScriptRoot "MailMerge.iss")
if ($LASTEXITCODE -ne 0) { throw "The installer did not compile." }

$hash = (Get-FileHash (Join-Path $Output "MailMergeSetup.exe") -Algorithm SHA256).Hash.ToLowerInvariant()
$latest = [ordered]@{ version = $package.version; sha256 = $hash } | ConvertTo-Json
[IO.File]::WriteAllText((Join-Path $Output "latest.json"), $latest)
Write-Output "Built MailMergeSetup.exe $($package.version) in $Output"
