# Installs the exact Inno Setup version used for releases. Meant for GitHub's build computers.
$ErrorActionPreference = "Stop"
$setup = Join-Path ([IO.Path]::GetTempPath()) "innosetup-6.7.3.exe"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
(New-Object Net.WebClient).DownloadFile("https://github.com/jrsoftware/issrc/releases/download/is-6_7_3/innosetup-6.7.3.exe", $setup)
if ((Get-FileHash $setup).Hash -ne "9C73C3BAE7ED48D44112A0F48E66742C00090BDB5BEF71D9D3C056C66E97B732") { throw "The Inno Setup download does not match the expected file." }
$process = Start-Process $setup "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/CURRENTUSER" -Wait -PassThru
if ($process.ExitCode -ne 0) { throw "Inno Setup could not be installed (code $($process.ExitCode))." }
