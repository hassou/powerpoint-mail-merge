$ErrorActionPreference = "Stop"

$compilerCandidates = @(
    (Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"),
    (Join-Path $env:WINDIR "Microsoft.NET\Framework\v4.0.30319\csc.exe")
)
$compiler = $compilerCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $compiler) { throw "The Windows .NET Framework C# compiler was not found." }

$outputDirectory = Join-Path $PSScriptRoot "PdfService\dist"
New-Item -ItemType Directory -Force -Path $outputDirectory | Out-Null
$output = Join-Path $outputDirectory "PowerPointMailMerge.PdfService.exe"
$source = @("Program.cs", "InlineImages.cs") | ForEach-Object { Join-Path $PSScriptRoot "PdfService\$_" }
$libraryDirectory = Join-Path $PSScriptRoot "PdfService\lib"
$powerPointInterop = Join-Path $libraryDirectory "Microsoft.Office.Interop.PowerPoint.dll"
$outlookInterop = Join-Path $libraryDirectory "Microsoft.Office.Interop.Outlook.dll"
$officeInterop = Join-Path $libraryDirectory "Office.dll"
if (!(Test-Path $powerPointInterop) -or !(Test-Path $outlookInterop) -or !(Test-Path $officeInterop)) { throw "Office interop assemblies are missing from companion/PdfService/lib." }
& $compiler /nologo /target:exe /optimize+ "/out:$output" /reference:System.dll /reference:System.Core.dll /reference:System.Web.Extensions.dll /reference:Microsoft.CSharp.dll "/reference:$powerPointInterop" "/reference:$outlookInterop" "/reference:$officeInterop" $source
if ($LASTEXITCODE -ne 0) { throw "Companion service compilation failed with exit code $LASTEXITCODE." }
Copy-Item (Join-Path $PSScriptRoot "PdfService\settings.example.json") (Join-Path $outputDirectory "settings.json") -Force
Copy-Item $powerPointInterop $outputDirectory -Force
Copy-Item $outlookInterop $outputDirectory -Force
Copy-Item $officeInterop $outputDirectory -Force
Write-Output "Built $output"