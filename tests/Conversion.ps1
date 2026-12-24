#requires -Version 7.2
param(
    [string]$App = "$PSScriptRoot\..\release\SmartPDFConverter_Portable.exe",
    [string]$Samples
)
$ErrorActionPreference = 'Stop'
$App = (Resolve-Path -LiteralPath $App).Path
$folder = Join-Path ([IO.Path]::GetTempPath()) ("SmartPDF tests – 東京 " + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($folder)
Write-Host "Test files kept for inspection at $folder"
if (!$Samples) {
    $Samples = Join-Path $folder 'originals'
    $compiler = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    & $compiler /nologo "/out:$folder\Samples.exe" "$PSScriptRoot\Samples.cs"
    if ($LASTEXITCODE -ne 0) { throw 'Cannot compile sample generator.' }
    & "$folder\Samples.exe" $Samples
    if ($LASTEXITCODE -ne 0) { throw 'Office sample generation failed.' }
}
$files = @()
$hashes = @{}
foreach ($type in 'doc','docx','ppt','pptx','xls','xlsx') {
    $example = @(Get-ChildItem -LiteralPath $Samples -File | Where-Object Extension -eq ".$type")
    if ($example.Count -ne 1) { throw "Need one sample in $Samples for .$type" }
    # Excel restricts square brackets in workbook paths.
    $label = if ($type.StartsWith('xls')) { 'test' } else { '[test]' }
    $path = Join-Path $folder ("Résumé (東京) & $label $type.$type")
    [IO.File]::Copy($example[0].FullName, $path)
    $hashes[$path] = (Get-FileHash -LiteralPath $path).Hash
    $files += $path
}
function Test-Conversion([string[]]$Paths,[int]$ExpectedExit) {
    $start = [Diagnostics.ProcessStartInfo]::new()
    $start.FileName = $App
    $start.UseShellExecute = $false
    $start.ArgumentList.Add('--quiet')
    foreach ($file in $Paths) { $start.ArgumentList.Add($file) }
    $proc = [Diagnostics.Process]::Start($start)
    if (!$proc.WaitForExit(240000)) { throw 'Conversion timed out. Check for an Office prompt.' }
    if ($proc.ExitCode -ne $ExpectedExit) { throw "Expected exit $ExpectedExit but got $($proc.ExitCode)." }
}
function Test-Pdf([string]$OutputFile) {
    $bytes = [IO.File]::ReadAllBytes($OutputFile)
    if ($bytes.Length -lt 500 -or [Text.Encoding]::ASCII.GetString($bytes,0,5) -ne '%PDF-') { throw "Invalid output $OutputFile" }
    if (Get-Command pdfinfo.exe -ErrorAction SilentlyContinue) {
        $info = & pdfinfo.exe $OutputFile
        if ($LASTEXITCODE -ne 0 -or !($info -match '^Pages:\s+2\s*$')) { throw "Expected 2 pages in $OutputFile" }
        Write-Host "Two-page PDF verified for $([IO.Path]::GetFileName($OutputFile))"
    }
}
Test-Conversion $files 0
foreach ($file in $files) {
    $pdf = [IO.Path]::ChangeExtension($file,'.pdf')
    Test-Pdf $pdf
    $hashes[$pdf] = (Get-FileHash -LiteralPath $pdf).Hash
}
$missing = Join-Path $folder 'Missing-private-document.docx'
Test-Conversion @($missing, $files[1], $files[3], $files[5]) 1
foreach ($file in $files[1],$files[3],$files[5]) {
    Test-Pdf (Join-Path $folder ([IO.Path]::GetFileNameWithoutExtension($file) + ' (2).pdf'))
}
foreach ($file in $hashes.Keys) {
    if ((Get-FileHash -LiteralPath $file).Hash -ne $hashes[$file]) { throw "File changed: $file" }
}
$log = Get-Content -LiteralPath "$env:LOCALAPPDATA\SmartPDFConverter\Logs\errors.log" -Tail 1
if ($log -notmatch 'FileNotFoundException' -or $log.Contains('private-document') -or $log.Contains($folder)) {
    throw 'Expected a redacted error for the missing file.'
}
Write-Host 'Batch, all formats, Unicode paths, collision protection, partial failure, privacy and source checks passed.'
