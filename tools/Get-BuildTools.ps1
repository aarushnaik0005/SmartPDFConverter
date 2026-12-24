# Run from build.ps1 with PowerShell 7 on x64 Windows. Nothing is installed system-wide.
param([string]$Cache,[string]$Stage)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[void][IO.Directory]::CreateDirectory($Cache)
function Get-VerifiedTool([string]$Url,[string]$Expected) {
    $file = Join-Path $Cache ($Url.Split('/')[-1])
    if (!(Test-Path -LiteralPath $file)) {
        Invoke-WebRequest -Uri $Url -OutFile $file -TimeoutSec 240 -MaximumRetryCount 2
    }
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $Expected) {
        throw "Build dependency failed SHA-256 verification. Check the cached file at $file"
    }
    return $file
}

$base = 'https://api.nuget.org/v3-flatcontainer'
$compiler = Get-VerifiedTool "$base/microsoft.net.compilers.toolset/4.14.0/microsoft.net.compilers.toolset.4.14.0.nupkg" '941A9CF3EA618D88D01A3DD6B1A45A06BCF07716A9F81CE4031CAA3EDD24A845'
$framework = Get-VerifiedTool "$base/microsoft.netframework.referenceassemblies.net462/1.0.3/microsoft.netframework.referenceassemblies.net462.1.0.3.nupkg" 'EE692A845743500910855D4C330CA6E9EF87C16E16F740E4474D187185D66E21'
$inno = Get-VerifiedTool 'https://github.com/jrsoftware/issrc/releases/download/is-7_1_1/innosetup-7.1.1-x64.exe' '8A5A6711C3766A6E5FB74F280BA0E3551E719CE94538D901FDBD1F8F9920B3F0'
[IO.Compression.ZipFile]::ExtractToDirectory($compiler, "$Stage\roslyn")
[IO.Compression.ZipFile]::ExtractToDirectory($framework, "$Stage\refs")
$options = '/PORTABLE=1 /CURRENTUSER /NOICONS /SP- /VERYSILENT /SUPPRESSMSGBOXES /NORESTART /DIR="{0}\Inno"' -f $Stage
$p = Start-Process -FilePath $inno -ArgumentList $options -WindowStyle Hidden -Wait -PassThru
if ($p.ExitCode -ne 0) { throw "Inno Setup bootstrap failed with exit code $($p.ExitCode)" }
if ((& "$Stage\Inno\ISCC.exe" --version) -ne '7.1.1') { throw 'Unexpected Inno Setup compiler version.' }
