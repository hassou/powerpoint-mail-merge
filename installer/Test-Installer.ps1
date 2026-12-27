# Installs the built setup, checks what PowerPoint would load, updates over it, and removes it.
# Meant for GitHub's build computers: it changes the current user's own Mail Merge installation.
param([string]$Setup = (Join-Path (Split-Path $PSScriptRoot -Parent) "release\MailMergeSetup.exe"))
$ErrorActionPreference = "Stop"

$version = (Get-Content (Join-Path (Split-Path $PSScriptRoot -Parent) "package.json") -Raw | ConvertFrom-Json).version
$folder = Join-Path ([Environment]::GetFolderPath("LocalApplicationData")) "Programs\PowerPoint Mail Merge"
$addIn = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PowerPointMailMerge.AddIn"
$classes = @{ "PowerPointMailMerge.AddIn" = "{2D9C1F54-6B1E-4F6E-8C34-5A7E1D90C3B2}"; "PowerPointMailMerge.Pane" = "{6E0F3B5C-7C0B-4E0B-9E57-0B8C5D2B7A41}" }
# 32-bit and 64-bit Office each read one of these.
$roots = "HKCU:\Software\Classes\CLSID", "HKCU:\Software\Classes\Wow6432Node\CLSID"

function Invoke-Setup($file) {
    $process = Start-Process $file "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART" -Wait -PassThru
    if ($process.ExitCode -ne 0) { throw "$file ended with code $($process.ExitCode)." }
}
function Assert($condition, $message) { if (-not $condition) { throw "Failed: $message" }; Write-Output "OK: $message" }

Invoke-Setup $Setup
Assert ((Get-ItemProperty $addIn).LoadBehavior -eq 3) "PowerPoint is told to load the add-in"
foreach ($name in $classes.Keys) {
    foreach ($root in $roots) {
        $server = Get-ItemProperty "$root\$($classes[$name])\InprocServer32"
        $library = $server.CodeBase.Substring(8).Replace("/", "\")
        Assert ($library -eq "$folder\$version\PowerPointMailMerge.Desktop.dll" -and (Test-Path $library)) "$name points to the installed file ($root)"
        Assert ([Reflection.AssemblyName]::GetAssemblyName($library).FullName -eq $server.Assembly) "$name has the right version"
    }
}
foreach ($shell in "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe", "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe") {
    # The location matters: another copy of the add-in on this PC must not pass for the installed one.
    $started = & $shell -NoProfile -Command "try { (New-Object -ComObject PowerPointMailMerge.AddIn).GetType().Assembly.Location } catch { `$_.Exception.Message }"
    Assert ($started -eq "$folder\$version\PowerPointMailMerge.Desktop.dll") "Windows can start the installed add-in ($shell): $started"
}
Invoke-Setup $Setup
Assert (Test-Path "$folder\$version\web\taskpane.html") "installing again works"
Invoke-Setup (Join-Path $folder "unins000.exe")
for ($wait = 0; $wait -lt 40 -and (Test-Path $folder); $wait++) { Start-Sleep -Milliseconds 250 }
Assert (-not (Test-Path $folder)) "the files are removed"
$left = @($addIn) + @($classes.Keys | ForEach-Object { "HKCU:\Software\Classes\$_"; foreach ($root in $roots) { "$root\$($classes[$_])" } }) | Where-Object { Test-Path $_ }
Assert (-not $left) "the registration is removed $left"
