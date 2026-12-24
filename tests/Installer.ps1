#requires -Version 7.2
# Test the same Inno script with disposable product, shortcut and registry paths.
param(
    [Parameter(Mandatory)][string]$Compiler,
    [Parameter(Mandatory)][string]$Script,
    [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Build
)
$ErrorActionPreference = 'Stop'
$testId = [guid]::NewGuid().ToString('N').Substring(0,12)
$qaBuild = Join-Path ([IO.Path]::GetTempPath()) "SmartPDFConverter-QA-$testId"
[void][IO.Directory]::CreateDirectory($qaBuild)
$qaProduct = "SmartPDFConverter.QA.$testId"
$qaRoot = "HKCU:\Software\$qaProduct"
$directory = Join-Path $env:LOCALAPPDATA "Programs\$qaProduct"
$legacy = "$directory.Legacy"
$logDir = Join-Path $env:LOCALAPPDATA "$qaProduct\Logs"
$owner = '7a6595e1-3a2b-4e06-8dd1-97180bd533f8'
$arpRoot = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall"
function Get-QARegistration {
    # Long Inno AppIds can be shortened and suffixed with a hash.
    Get-ChildItem -LiteralPath $arpRoot | Where-Object PSChildName -like "$qaProduct.*_is1"
}
$shortcut = Join-Path ([Environment]::GetFolderPath('Programs')) "$qaProduct.lnk"
$exe = "$directory\SmartPDFConverter.exe"
$paths = foreach ($ext in '.doc','.docx','.ppt','.pptx','.xls','.xlsx') {
    "$qaRoot\Classes\SystemFileAssociations\$ext\shell"
}
$installedHash = (Get-FileHash -LiteralPath "$Build\SmartPDFConverter.exe").Hash
if (Get-QARegistration) { throw 'Test registration already exists.' }
foreach ($item in $directory,$legacy,$qaRoot,$shortcut,$logDir) {
    if (Test-Path -LiteralPath $item) { throw "Test path already exists. $item" }
}
Write-Host "Isolated product $qaProduct"
function New-TestSetup([string]$Number,[string]$Label) {
    & $Compiler --quiet --no-ide-signtools "--define=AppVer=$Number" "--define=TestId=$testId" "--output-dir=$qaBuild" "--output-filename=QA-$Label" $Script
    if ($LASTEXITCODE -ne 0) { throw 'Cannot compile test setup.' }
}
function Invoke-QAInstaller([string]$Path,[string]$Step,[switch]$ExpectFailure) {
    $opts = '/SP- /VERYSILENT /SUPPRESSMSGBOXES /NORESTART /LOG="{0}\QA-{1}.log"' -f $Build,$Step
    $p = Start-Process -FilePath $Path -WindowStyle Hidden -ArgumentList $opts -Wait -PassThru
    if (($p.ExitCode -eq 0) -eq $ExpectFailure.IsPresent) {
        throw "Unexpected $Step result $($p.ExitCode). See build\QA-$Step.log."
    }
    Write-Host "Installer $Step returned $($p.ExitCode)."
}
function Test-QAInstall([string]$Expected) {
    if ((Get-FileHash -LiteralPath $exe).Hash -ne $installedHash) { throw 'Installed binary differs.' }
    if (!(Test-Path -LiteralPath $shortcut)) { throw 'Shortcut missing.' }
    $registrations = @(Get-QARegistration)
    if ($registrations.Count -ne 1 -or $registrations[0].GetValue('DisplayVersion') -ne $Expected) { throw 'Version not registered.' }
    foreach ($path in $paths) {
        $key = "$path\SmartPDFConverter.Export"
        $verb = Get-Item -LiteralPath $key
        if ($verb.GetValue('MUIVerb') -ne 'Convert to PDF' -or $verb.GetValue('Owner') -ne $owner -or
            $verb.GetValue('MultiSelectModel') -ne 'Document' -or
            (Get-Item -LiteralPath "$key\command").GetValue('') -ne ('"{0}" "%1"' -f $exe)) {
            throw "Bad registry values at $key"
        }
    }
}
function Remove-QAInstall([string]$Step) {
    $unins = Join-Path $directory 'unins000.exe'
    if (!(Test-Path -LiteralPath $unins)) { throw 'Test uninstaller missing.' }
    Invoke-QAInstaller $unins $Step
    for ($attempt=0; $attempt -lt 30 -and (Test-Path -LiteralPath $directory); $attempt++) { Start-Sleep -Milliseconds 250 }
    if (Get-QARegistration) { throw 'Uninstall entry left behind.' }
    foreach ($item in @($directory,$shortcut) + @($paths | ForEach-Object { "$_\SmartPDFConverter.Export" })) {
        if (Test-Path -LiteralPath $item) { throw "Left behind $item" }
    }
}
New-TestSetup '1.0.9' 'prior'
New-TestSetup $Version 'current'
try {
    Invoke-QAInstaller "$qaBuild\QA-prior.exe" 'fresh'
    Test-QAInstall '1.0.9'
    Invoke-QAInstaller "$qaBuild\QA-current.exe" 'upgrade'
    Test-QAInstall $Version
    Invoke-QAInstaller "$qaBuild\QA-prior.exe" 'downgrade' -ExpectFailure
    Test-QAInstall $Version
    Invoke-QAInstaller "$qaBuild\QA-current.exe" 'repair'
    Test-QAInstall $Version
    [void][IO.Directory]::CreateDirectory($logDir)
    [IO.File]::WriteAllText("$logDir\errors.log",'log test')
    [IO.File]::WriteAllText("$logDir\errors.log.1",'log test')
    $sibling = New-Item -Path "$($paths[0])\OtherApplication" -Force
    $sibling.SetValue('TestValue','keep')
    Remove-QAInstall 'uninstall'
    if (Test-Path -LiteralPath $logDir) { throw 'Logs remained after uninstall.' }
    if ((Get-ItemPropertyValue -LiteralPath "$($paths[0])\OtherApplication" -Name TestValue) -ne 'keep') {
        throw 'Sibling entry was modified.'
    }
    $foreign = "$($paths[5])\SmartPDFConverter.Export"
    $key = New-Item -Path $foreign -Force
    $key.SetValue('Owner','unrecognized')
    Invoke-QAInstaller "$qaBuild\QA-current.exe" 'conflict' -ExpectFailure
    if ((Get-ItemPropertyValue -LiteralPath $foreign -Name Owner) -ne 'unrecognized' -or (Test-Path -LiteralPath $exe)) {
        throw 'Unrecognized registration was not protected.'
    }
    Remove-Item -LiteralPath $foreign -Force

    # Only disposable fixtures are created. Real class registrations are never targeted.
    $marker = '407da214-4eb5-4455-9bc1-9f9c912bb595'
    $key = New-Item -Path "$qaRoot\LegacyUninstall" -Force
    $key.SetValue('OfficeToPdfId',$marker)
    $key.SetValue('InstallLocation',$legacy)
    $key.SetValue('DisplayVersion','1.0.0')
    [void][IO.Directory]::CreateDirectory($legacy)
    [IO.File]::WriteAllText("$legacy\OfficeToPdf.exe",'legacy test fixture')
    foreach ($path in $paths[0..3]) {
        $key = New-Item -Path "$path\OfficeToPdf.Export" -Force
        $key.SetValue('OfficeToPdfId',$marker)
        $cmd = $key.CreateSubKey('command')
        $cmd.SetValue('', ('"{0}\OfficeToPdf.exe" "%1"' -f $legacy))
        $cmd.Close()
    }
    Invoke-QAInstaller "$qaBuild\QA-current.exe" 'legacy'
    Test-QAInstall $Version
    if (Test-Path -LiteralPath "$qaRoot\LegacyUninstall") { throw 'Old registration still present.' }
    if (Test-Path -LiteralPath "$legacy\OfficeToPdf.exe") { throw 'Old binary still present.' }
    foreach ($path in $paths) {
        if (Test-Path -LiteralPath "$path\OfficeToPdf.Export") { throw 'Old verb remained.' }
    }
    Remove-QAInstall 'remove-migration'
    Write-Host 'Isolated setup, upgrade, downgrade prevention, repair, migration, conflict handling, log cleanup and uninstallation passed.'
}
finally {
    if (Test-Path -LiteralPath "$directory\unins000.exe") { Invoke-QAInstaller "$directory\unins000.exe" 'cleanup' }
    if ($qaRoot -eq "HKCU:\Software\SmartPDFConverter.QA.$testId" -and $testId -match '^[0-9a-f]{12}$' -and (Test-Path -LiteralPath $qaRoot)) {
        Remove-Item -LiteralPath $qaRoot -Recurse -Force
    }
    if ((Test-Path -LiteralPath "$legacy\OfficeToPdf.exe") -and [IO.File]::ReadAllText("$legacy\OfficeToPdf.exe") -eq 'legacy test fixture') {
        Remove-Item -LiteralPath "$legacy\OfficeToPdf.exe"
        [IO.Directory]::Delete($legacy,$false)
    }
    foreach ($setupFile in 'QA-prior.exe','QA-current.exe') {
        $path = Join-Path $qaBuild $setupFile
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    }
    [IO.Directory]::Delete($qaBuild,$false)
}
