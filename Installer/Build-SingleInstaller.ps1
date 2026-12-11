[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$PayloadZip,

    [Parameter(Mandatory)]
    [string]$OutputDirectory,

    [Parameter(Mandatory)]
    [string]$Csc
)

$ErrorActionPreference = 'Stop'
$payload = (Resolve-Path -LiteralPath $PayloadZip).Path
$compiler = (Get-Command $Csc -CommandType Application -ErrorAction Stop).Source
$source = Join-Path $PSScriptRoot 'Setup.cs'
$null = New-Item -ItemType Directory -Path $OutputDirectory -Force
$target = Join-Path (Resolve-Path -LiteralPath $OutputDirectory).Path 'Setup.exe'

Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive = [IO.Compression.ZipFile]::OpenRead($payload)
try {
    $manifest = $archive.GetEntry('RdReportVsto.vsto')
    if (!$manifest -or !$archive.GetEntry('setup.exe')) {
        throw 'Expected the complete ClickOnce publish ZIP with setup.exe and RdReportVsto.vsto at its root.'
    }
    $reader = [IO.StreamReader]::new($manifest.Open())
    try { [xml]$deployment = $reader.ReadToEnd() } finally { $reader.Dispose() }
    $version = $deployment.DocumentElement.SelectSingleNode("*[local-name()='assemblyIdentity']").GetAttribute('version')
    if ($version -ne '1.1.0.0') {
        throw "This installer source expects the v1.1.0 deployment. The input reports $version."
    }
}
finally { $archive.Dispose() }

& $compiler /nologo /target:winexe /optimize+ /deterministic+ "/out:$target" `
    "/resource:$payload,RDReportInstaller.zip" /reference:System.Windows.Forms.dll `
    /reference:System.IO.Compression.dll /reference:System.IO.Compression.FileSystem.dll $source
if ($LASTEXITCODE -ne 0) {
    throw "Installer compilation failed with exit code $LASTEXITCODE."
}
Write-Output $target
