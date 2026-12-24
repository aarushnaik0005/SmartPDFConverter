#requires -Version 7.2
[CmdletBinding()]
param(
    [string]$Cache = (Join-Path $env:LOCALAPPDATA 'SmartPDFConverter-BuildCache'),
    [switch]$TestInstaller
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if (!$IsWindows -or ![Environment]::Is64BitOperatingSystem) { throw 'Use a 64-bit Windows build host.' }
$root = $PSScriptRoot
$version = (Get-Content -Raw -LiteralPath "$root\VERSION").Trim()
if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'VERSION must be major.minor.patch.' }
$cachePath = [IO.Path]::GetFullPath($Cache)
$build = Join-Path $root 'build'
$release = Join-Path $root 'release'
$stage = Join-Path ([IO.Path]::GetTempPath()) ('SmartPDFBuild-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($stage)
[void][IO.Directory]::CreateDirectory($build)
Push-Location -LiteralPath $root
try {
    & "$root\tools\Get-BuildTools.ps1" -Cache $cachePath -Stage $stage
    $csc = "$stage\roslyn\tasks\net472\csc.exe"
    $iscc = "$stage\Inno\ISCC.exe"
    $refs = "$stage\refs\build\.NETFramework\v4.6.2"
    $flags = @('/nologo','/noconfig','/nostdlib+','/target:winexe','/platform:anycpu','/optimize+',
        '/deterministic+','/warnaserror+','/langversion:7.3','/codepage:65001',
        '/win32icon:Pdf.ico','/win32manifest:packaging\app.manifest','/out:build\SmartPDFConverter.exe')
    foreach ($ref in 'mscorlib','System','System.Core','Microsoft.CSharp','System.Windows.Forms','System.Drawing') {
        $flags += "/reference:$refs\$ref.dll"
    }
    @(
        '[assembly: System.Reflection.AssemblyVersion("' + $version + '.0")]'
        '[assembly: System.Reflection.AssemblyFileVersion("' + $version + '.0")]'
        '[assembly: System.Reflection.AssemblyInformationalVersion("' + $version + '")]'
    ) | Set-Content -LiteralPath "$build\Version.cs" -Encoding ascii
    & $csc @flags Converter.cs Batch.cs OfficeToPdf.cs build\Version.cs
    if ($LASTEXITCODE -ne 0) { throw 'Application compilation failed.' }
    $app = "$build\SmartPDFConverter.exe"
    if ([Diagnostics.FileVersionInfo]::GetVersionInfo($app).FileVersion -ne "$version.0") {
        throw 'File version mismatch.'
    }

    & $csc /nologo /deterministic+ /target:exe /out:build\Checks.exe Converter.cs Batch.cs tests\Check.cs
    if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed.' }
    & "$build\Checks.exe" --self-test
    if ($LASTEXITCODE -ne 0) { throw 'Self-tests failed.' }

    $setup = "$stage\SmartPDFConverter_Setup.exe"
    $iss = "$root\packaging\SmartPDFConverter.iss"
    & $iscc --no-ide-signtools "--define=AppVer=$version" "--output-dir=$stage" $iss
    if ($LASTEXITCODE -ne 0 -or !(Test-Path -LiteralPath $setup)) { throw 'Installer compilation failed.' }
    if ($TestInstaller) {
        & "$root\tests\Installer.ps1" -Compiler $iscc -Script $iss -Version $version -Build $build
    }
    [void][IO.Directory]::CreateDirectory($release)
    $names = @('SmartPDFConverter_Setup.exe','SmartPDFConverter_Portable.exe','README.md','THIRD_PARTY_NOTICES.md')
    Copy-Item -LiteralPath $setup -Destination "$release\$($names[0])" -Force
    Copy-Item -LiteralPath $app -Destination "$release\$($names[1])" -Force
    Copy-Item -LiteralPath "$root\docs\Release-README.md" -Destination "$release\README.md" -Force
    Copy-Item -LiteralPath "$root\THIRD_PARTY_NOTICES.md" -Destination $release -Force
    $names | ForEach-Object {
        $hash = (Get-FileHash -LiteralPath "$release\$_" -Algorithm SHA256).Hash.ToLowerInvariant()
        "$hash  $_"
    } | Set-Content -LiteralPath "$release\SHA256SUMS.txt" -Encoding ascii
    & "$root\tests\Verify-Release.ps1" -Directory $release
    Write-Host "SmartPDFConverter $version ready at $release"
}
finally {
    Pop-Location
    $resolved = (Resolve-Path -LiteralPath $stage).Path
    if ((Split-Path $resolved -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and
        (Split-Path $resolved -Leaf) -match '^SmartPDFBuild-[0-9a-f]{32}$' -and
        $resolved -eq $stage) {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
