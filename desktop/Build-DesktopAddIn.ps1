# Builds the desktop add-in into desktop\dist. Close PowerPoint first if the add-in is registered.
param([string]$Output = (Join-Path $PSScriptRoot "dist"))
$ErrorActionPreference = "Stop"

$project = Split-Path $PSScriptRoot -Parent
$webView = Join-Path $PSScriptRoot "lib\webview2-1.0.4402.50"
$interop = Join-Path $project "companion\PdfService\lib"
$compiler = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$facades = Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\System.Runtime"
if (-not (Test-Path $webView)) { throw "The WebView2 SDK 1.0.4402.50 is missing from $webView." }

New-Item -ItemType Directory -Force -Path $output | Out-Null
$package = Get-Content (Join-Path $project "package.json") -Raw | ConvertFrom-Json
if ($package.version -notmatch '^\d+\.\d+\.\d+$') { throw "The version in package.json must look like 1.2.3." }
$repository = $package.repository.url -replace '^git\+', '' -replace '\.git$', ''
if ($repository -notmatch '^https://github\.com/[\w.-]+/[\w.-]+$') { throw "The repository address in package.json is not a GitHub repository." }
$buildInfo = Join-Path ([IO.Path]::GetTempPath()) "MailMergeBuildInfo-$([guid]::NewGuid().ToString('N')).cs"
Set-Content $buildInfo -Encoding utf8 -Value @"
[assembly: System.Reflection.AssemblyTitle("PowerPoint Mail Merge")]
[assembly: System.Reflection.AssemblyProduct("PowerPoint Mail Merge")]
[assembly: System.Reflection.AssemblyVersion("$($package.version).0")]
namespace PowerPointMailMerge.Desktop
{
    internal static class BuildInfo
    {
        public const string Version = "$($package.version)";
        public const string Releases = "$repository/releases/";
    }
}
"@
$runtime = Get-ChildItem $facades -Recurse -Filter System.Runtime.dll | Select-Object -First 1
& $compiler /nologo /target:library /optimize+ /warnaserror+ "/out:$output\PowerPointMailMerge.Desktop.dll" `
    /reference:System.dll /reference:System.Core.dll /reference:System.Net.Http.dll /reference:System.Drawing.dll /reference:System.Web.Extensions.dll /reference:System.Windows.Forms.dll "/reference:$($runtime.FullName)" `
    "/reference:$webView\Microsoft.Web.WebView2.Core.dll" "/reference:$webView\Microsoft.Web.WebView2.WinForms.dll" `
    "/link:$interop\Office.dll" "/link:$interop\Microsoft.Office.Interop.PowerPoint.dll" "/link:$interop\Microsoft.Office.Interop.Outlook.dll" "$PSScriptRoot\src\*.cs" "$project\companion\PdfService\InlineImages.cs" $buildInfo
Remove-Item $buildInfo
if ($LASTEXITCODE -ne 0) { throw "The add-in did not compile." }
Copy-Item "$webView\*.dll", "$webView\LICENSE.txt" $output -Force
foreach ($architecture in "x64", "x86") { Copy-Item "$webView\$architecture" $output -Recurse -Force }

Push-Location $project
try { & npx.cmd webpack --config webpack.desktop.config.js --output-path "$Output\web" }
finally { Pop-Location }
if ($LASTEXITCODE -ne 0) { throw "The pane did not build." }
Write-Output "Built $output"
