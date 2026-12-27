# Adds the desktop add-in to PowerPoint for the current Windows user, or removes it with -Remove.
# No administrator rights are needed. Close PowerPoint first.
param([switch]$Remove)
$ErrorActionPreference = "Stop"

if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw "Close PowerPoint first, then run this again." }
$addInKey = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PowerPointMailMerge.AddIn"
$classes = @(
    @{ ProgId = "PowerPointMailMerge.AddIn"; Clsid = "{2D9C1F54-6B1E-4F6E-8C34-5A7E1D90C3B2}"; Class = "PowerPointMailMerge.Desktop.AddIn" },
    @{ ProgId = "PowerPointMailMerge.Pane"; Clsid = "{6E0F3B5C-7C0B-4E0B-9E57-0B8C5D2B7A41}"; Class = "PowerPointMailMerge.Desktop.PaneControl" }
)
# The second location is the one 32-bit Office reads.
$roots = "HKCU:\Software\Classes\CLSID", "HKCU:\Software\Classes\Wow6432Node\CLSID"

$keys = @($addInKey)
foreach ($class in $classes) {
    $keys += "HKCU:\Software\Classes\$($class.ProgId)"
    foreach ($root in $roots) { $keys += "$root\$($class.Clsid)" }
}
foreach ($key in $keys) { if (Test-Path $key) { Remove-Item $key -Recurse -Force } }
if ($Remove) { Write-Output "Removed Mail Merge from PowerPoint."; return }

$library = Join-Path $PSScriptRoot "dist\PowerPointMailMerge.Desktop.dll"
if (-not (Test-Path $library)) { throw "Build the add-in first with .\desktop\Build-DesktopAddIn.ps1." }
$assembly = [Reflection.AssemblyName]::GetAssemblyName($library).FullName
foreach ($class in $classes) {
    New-Item "HKCU:\Software\Classes\$($class.ProgId)\CLSID" -Force -Value $class.Clsid | Out-Null
    foreach ($root in $roots) {
        $key = "$root\$($class.Clsid)"
        New-Item $key -Force -Value $class.Class | Out-Null
        New-Item "$key\ProgId" -Force -Value $class.ProgId | Out-Null
        New-Item "$key\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" -Force | Out-Null
        New-Item "$key\InprocServer32" -Force -Value "mscoree.dll" | Out-Null
        $values = @{ ThreadingModel = "Both"; Class = $class.Class; Assembly = $assembly; RuntimeVersion = "v4.0.30319"; CodeBase = "file:///" + $library.Replace("\", "/") }
        foreach ($name in $values.Keys) { New-ItemProperty "$key\InprocServer32" -Name $name -Value $values[$name] -Force | Out-Null }
    }
}
New-Item $addInKey -Force | Out-Null
New-ItemProperty $addInKey -Name FriendlyName -Value "PowerPoint Mail Merge" | Out-Null
New-ItemProperty $addInKey -Name Description -Value "Creates a personalized PDF for each person in a list." | Out-Null
New-ItemProperty $addInKey -Name LoadBehavior -PropertyType DWord -Value 3 | Out-Null
Write-Output "Added Mail Merge to PowerPoint. Open PowerPoint and choose Home > Mail Merge (desktop)."
