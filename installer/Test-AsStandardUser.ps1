# Runs Test-Installer.ps1 as a new standard Windows user. Only for GitHub's throwaway build computers.
# Their own account always runs with administrator rights, where .NET ignores add-ins that are
# installed for one user. PowerPoint normally runs without those rights.
$ErrorActionPreference = "Stop"
if ($env:GITHUB_ACTIONS -ne "true") { throw "This creates a Windows user, so it only runs on GitHub's build computers." }

$project = Split-Path $PSScriptRoot -Parent
$shared = Join-Path $env:PUBLIC "MailMergeTest"
New-Item -ItemType Directory "$shared\installer", "$shared\release" | Out-Null
Copy-Item "$project\package.json" $shared
Copy-Item "$PSScriptRoot\Test-Installer.ps1" "$shared\installer"
Copy-Item "$project\release\MailMergeSetup.exe" "$shared\release"
@'
$local = [Environment]::GetFolderPath("LocalApplicationData")
$env:USERPROFILE = [Environment]::GetFolderPath("UserProfile"); $env:LOCALAPPDATA = $local; $env:APPDATA = [Environment]::GetFolderPath("ApplicationData")
$env:TEMP = $env:TMP = (New-Item -ItemType Directory -Force "$local\Temp").FullName
Write-Output "User: $([Security.Principal.WindowsIdentity]::GetCurrent().Name), $((whoami.exe /groups | Select-String 'Mandatory Label') -replace '\s+', ' ')"
try { & "$PSScriptRoot\installer\Test-Installer.ps1"; exit 0 } catch { Write-Output "$_"; exit 1 }
'@ | Set-Content "$shared\run.ps1" -Encoding UTF8

$password = ConvertTo-SecureString "Aa1!$([guid]::NewGuid().ToString('N'))" -AsPlainText -Force
New-LocalUser -Name "mailmergetest" -Password $password | Out-Null
Add-LocalGroupMember -SID "S-1-5-32-545" -Member "mailmergetest"
$credential = New-Object Management.Automation.PSCredential("$env:COMPUTERNAME\mailmergetest", $password)
$process = Start-Process powershell.exe "-NoProfile -ExecutionPolicy Bypass -File $shared\run.ps1" -Credential $credential -LoadUserProfile -WorkingDirectory $shared `
    -RedirectStandardOutput "$shared.out.txt" -RedirectStandardError "$shared.err.txt" -PassThru
$null = $process.Handle
$finished = $process.WaitForExit(180000)
Get-Content "$shared.out.txt", "$shared.err.txt"
if (-not $finished) { throw "The installer test did not finish." }
if ($process.ExitCode -ne 0) { throw "The installer test failed." }
