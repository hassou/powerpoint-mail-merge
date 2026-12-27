# Creates the "Mail Merge" desktop shortcut that starts everything on demand.
$ErrorActionPreference = "Stop"

$launcher = Join-Path $PSScriptRoot "Start-MailMerge.ps1"
$path = Join-Path ([Environment]::GetFolderPath("Desktop")) "Mail Merge.lnk"
$shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut($path)
# conhost keeps the launcher in a classic console window, which it can hide once everything has started.
$shortcut.TargetPath = Join-Path $env:WINDIR "System32\conhost.exe"
$shortcut.Arguments = "powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File `"$launcher`""
$shortcut.WorkingDirectory = Split-Path $PSScriptRoot -Parent
$shortcut.Description = "Start the PowerPoint Mail Merge add-in and its PDF/email service."
$powerPoint = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\powerpnt.exe" -ErrorAction SilentlyContinue
if ($powerPoint) { $shortcut.IconLocation = "$($powerPoint.'(default)'),0" }
$shortcut.Save()
Write-Output "Created $path"
