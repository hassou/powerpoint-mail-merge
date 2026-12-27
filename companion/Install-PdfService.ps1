#Requires -RunAsAdministrator
$ErrorActionPreference = "Stop"

$service = Join-Path $PSScriptRoot "PdfService\dist\PowerPointMailMerge.PdfService.exe"
if (-not (Test-Path $service)) { throw "Build the companion first with .\companion\Build-PdfService.ps1." }
$user = "$env:USERDOMAIN\$env:USERNAME"
$certificate = New-SelfSignedCertificate -DnsName "localhost" -CertStoreLocation "Cert:\LocalMachine\My" -FriendlyName "PowerPoint Mail Merge PDF Service" -Type SSLServerAuthentication -NotAfter (Get-Date).AddYears(3)
$tempCertificate = Join-Path $env:TEMP "PowerPointMailMergeLocalhost.cer"
Export-Certificate -Cert $certificate -FilePath $tempCertificate | Out-Null
Import-Certificate -FilePath $tempCertificate -CertStoreLocation "Cert:\LocalMachine\Root" | Out-Null
Remove-Item $tempCertificate -Force

$applicationId = "{8b43a8a1-d1e7-4d4e-b352-b282e78d59cf}"
netsh http add sslcert hostnameport=localhost:49443 certhash=$($certificate.Thumbprint) appid=$applicationId certstorename=MY | Out-Null
if ($LASTEXITCODE -ne 0) { throw "Could not bind the localhost TLS certificate. Remove an existing binding on port 49443 and retry." }
netsh http add urlacl url=https://localhost:49443/ user=$user | Out-Null
if ($LASTEXITCODE -ne 0) { throw "Could not reserve the local HTTPS URL for $user." }

# Earlier versions started the service at sign-in. It now runs only when the shortcut is used.
$taskName = "PowerPoint Mail Merge PDF Service"
if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
}
& (Join-Path $PSScriptRoot "New-MailMergeShortcut.ps1")
Write-Output "Installed the local PDF service for $user. Double-click Mail Merge on the desktop to start it."
