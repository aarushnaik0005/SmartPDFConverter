param([string]$Directory = (Join-Path $PSScriptRoot '..\release'))
$ErrorActionPreference = 'Stop'
$expected = @('SmartPDFConverter_Setup.exe','SmartPDFConverter_Portable.exe','README.md','THIRD_PARTY_NOTICES.md')
$lines = @(Get-Content -LiteralPath "$Directory\SHA256SUMS.txt")
if ($lines.Count -ne $expected.Count) { throw 'Unexpected checksum count.' }
foreach ($line in $lines) {
    if ($line -cnotmatch '^([0-9a-f]{64})  ([a-zA-Z0-9_.]+)$') { throw 'Invalid SHA256SUMS.txt.' }
    $digest = $Matches[1]
    $name = $Matches[2]
    if ($expected -cnotcontains $name) { throw "Unexpected or duplicate file $name" }
    if ((Get-FileHash -LiteralPath "$Directory\$name" -Algorithm SHA256).Hash -ne $digest) { throw "Checksum mismatch for $name" }
    $expected = @($expected | Where-Object { $_ -cne $name })
}
if ($expected.Count -ne 0) { throw 'Missing checksum.' }
$version = (Get-Content -LiteralPath "$PSScriptRoot\..\VERSION" -Raw).Trim()
foreach ($file in 'SmartPDFConverter_Setup.exe','SmartPDFConverter_Portable.exe') {
    if ([Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $Directory $file)).FileVersion.Trim() -ne "$version.0") {
        throw "Incorrect product version in $file"
    }
}
Write-Host 'Release hashes and binary versions verified.'
