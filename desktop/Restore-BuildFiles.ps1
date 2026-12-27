# Downloads Microsoft's build files from NuGet. Each file must match the hash recorded here.
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$project = Split-Path $PSScriptRoot -Parent
$interop = Join-Path $project "companion\PdfService\lib"
$webView = Join-Path $PSScriptRoot "lib\webview2-1.0.4402.50"
$packages = @(
    @{ Id = "microsoft.web.webview2"; Version = "1.0.4402.50"; Files = @(
        @{ Name = "Microsoft.Web.WebView2.Core.dll"; Like = "*/net462/*"; To = $webView; Hash = "E0D7CE1A7CD11F5BA3CA15986EEF8FEE405B40B72AA69D0FA98030BAA910B9E7" },
        @{ Name = "Microsoft.Web.WebView2.WinForms.dll"; Like = "*/net462/*"; To = $webView; Hash = "8427511721A4CB7ADA8D0E4466A46EF34106A20F9DFDF51F3FF0B12D969EC494" },
        @{ Name = "WebView2Loader.dll"; Like = "*win-x64/*"; To = "$webView\x64"; Hash = "AAB9CEDC175F7C4173A864E4D8B5708CCDE7A2BD5FD07EA7365E85944E6AAFF3" },
        @{ Name = "WebView2Loader.dll"; Like = "*win-x86/*"; To = "$webView\x86"; Hash = "7782C66AE298078F23AC495E3A764B893C2188EE2D228504D1162C46349A2516" },
        @{ Name = "LICENSE.txt"; Like = "*"; To = $webView; Hash = "0AF8F1B807512AAE39C2AC1AA4D0CAE65CABECB6FD554B8439A5162A0D6ECA55" }) },
    @{ Id = "microsoft.office.interop.outlook"; Version = "15.0.4797.1003"; Files = @(
        @{ Name = "Microsoft.Office.Interop.Outlook.dll"; Like = "*"; To = $interop; Hash = "1B452381646A1BC897D57B40BFB634A5F9F07BAE1A06B7784AB52FCC8B337827" }) },
    @{ Id = "microsoft.office.interop.powerpoint"; Version = "15.0.4420.1017"; Files = @(
        @{ Name = "Microsoft.Office.Interop.PowerPoint.dll"; Like = "*"; To = $interop; Hash = "E252DB17CFD1BB58EEA20B5D8CA2B676236C8B015985B36398C569E5A67F0F0B" }) },
    @{ Id = "microsoftofficecore"; Version = "15.0.0"; Files = @(
        @{ Name = "Office.dll"; Like = "*"; To = $interop; Hash = "DC1C9337435FA37201DBB8C012E0397E0A1BAE7273305CA397FEED566BA0F9E9" }) }
)

foreach ($package in $packages) {
    $missing = @($package.Files | Where-Object {
        $target = Join-Path $_.To $_.Name
        -not ((Test-Path $target) -and (Get-FileHash $target).Hash -eq $_.Hash)
    })
    if ($missing.Count -eq 0) { continue }
    $archive = Join-Path ([IO.Path]::GetTempPath()) "$($package.Id).$([guid]::NewGuid().ToString('N')).zip"
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    (New-Object Net.WebClient).DownloadFile("https://api.nuget.org/v3-flatcontainer/$($package.Id)/$($package.Version)/$($package.Id).$($package.Version).nupkg", $archive)
    $zip = [IO.Compression.ZipFile]::OpenRead($archive)
    try {
        foreach ($file in $missing) {
            New-Item -ItemType Directory -Force -Path $file.To | Out-Null
            $target = Join-Path $file.To $file.Name
            $found = $false
            foreach ($entry in ($zip.Entries | Where-Object { $_.Name -eq $file.Name -and "/$($_.FullName)" -like $file.Like })) {
                [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $target, $true)
                if ((Get-FileHash $target).Hash -eq $file.Hash) { $found = $true; break }
                Remove-Item $target
            }
            if (-not $found) { throw "$($file.Name) in $($package.Id) does not match the expected file. The package holds: $($zip.Entries.FullName -like '*.dll' -join ', ')" }
        }
    }
    finally { $zip.Dispose(); Remove-Item $archive }
}
Write-Output "The build files are in place."
