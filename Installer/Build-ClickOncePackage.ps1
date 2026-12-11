[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$OutputDirectory,
    [string]$VisualStudioPath
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (!$VisualStudioPath) {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
    $VisualStudioPath = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Workload.Office -property installationPath
    if (!$VisualStudioPath) { throw 'Visual Studio with the Office/SharePoint development workload is required.' }
}
$msbuild = Join-Path $VisualStudioPath 'MSBuild/Current/Bin/amd64/MSBuild.exe'
$csc = Join-Path $VisualStudioPath 'MSBuild/Current/Bin/Roslyn/csc.exe'
$pia = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Shared/Visual Studio Tools for Office/PIA/Office15'
foreach ($path in $msbuild, $csc, (Join-Path $pia 'Office.dll'), (Join-Path $pia 'Microsoft.Office.Interop.Excel.dll')) {
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "Build dependency missing: $path" }
}

$output = (New-Item -ItemType Directory -Path $OutputDirectory -Force).FullName
$work = (New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid()))).FullName
$publish = Join-Path $work 'publish'
$zip = Join-Path $output 'RD-Report-PDF-v1.1.0-Installer.zip'
$certificate = $null
try {
    $certificate = New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=RD Report PDF CI Build' -CertStoreLocation 'Cert:\CurrentUser\My' -Provider 'Microsoft Enhanced RSA and AES Cryptographic Provider' -KeyLength 2048 -HashAlgorithm SHA256
    $buildArgs = @(
        '/restore', '/t:Rebuild;Publish', '/p:Configuration=Release', "/p:OfficePiaDirectory=$pia",
        '/p:SignManifests=true', "/p:ManifestCertificateThumbprint=$($certificate.Thumbprint)", '/p:ManifestKeyFile=',
        '/p:DebugSymbols=false', '/p:DebugType=None', "/p:PublishDir=$publish\", '/p:PublishUrl=publish/',
        '/p:IsWebBootstrapper=false', '/p:InstallFrom=Disk', '/p:UpdateEnabled=false', '/p:MapFileExtensions=true',
        '/p:ProductName=RD Report PDF', '/p:PublisherName=RD Report PDF', '/v:minimal'
    )
    & $msbuild (Join-Path $root 'Vsto/RdReportVsto.csproj') @buildArgs
    if ($LASTEXITCODE -ne 0) { throw "ClickOnce publish failed with exit code $LASTEXITCODE." }

    $expectedFiles = @(
        'setup.exe', 'RdReportVsto.vsto',
        'Application Files/RdReportVsto_1_1_0_0/RdReportVsto.dll.manifest',
        'Application Files/RdReportVsto_1_1_0_0/RdReportVsto.dll.deploy'
    )
    foreach ($file in $expectedFiles) {
        if (!(Test-Path -LiteralPath (Join-Path $publish $file) -PathType Leaf)) { throw "Missing ClickOnce output: $file" }
    }
    foreach ($file in $expectedFiles[1, 2]) {
        [xml]$manifest = Get-Content -LiteralPath (Join-Path $publish $file) -Raw
        if (!$manifest.DocumentElement.SelectSingleNode("*[local-name()='Signature']")) {
            throw "Missing manifest signature: $file"
        }
    }
    foreach ($name in 'LICENSE', 'USER-GUIDE.md') {
        Copy-Item -LiteralPath (Join-Path $root $name) -Destination $publish
    }
    'CI verification build. The ClickOnce manifests use a temporary self-signed certificate. The outer Setup.exe is unsigned.' |
        Set-Content -LiteralPath (Join-Path $publish 'BUILD-NOTES.txt')
    Compress-Archive -Path (Join-Path $publish '*') -DestinationPath $zip -Force
    $setup = & (Join-Path $PSScriptRoot 'Build-SingleInstaller.ps1') -PayloadZip $zip -OutputDirectory $output -Csc $csc

    $embedded = [Reflection.Assembly]::LoadFile($setup).GetManifestResourceStream('RDReportInstaller.zip')
    if (!$embedded) { throw 'Setup.exe is missing its ClickOnce payload.' }
    try { $embeddedHash = (Get-FileHash -InputStream $embedded).Hash } finally { $embedded.Dispose() }
    if ($embeddedHash -ne (Get-FileHash -LiteralPath $zip).Hash) {
        throw 'Setup.exe contains a different payload from the published ZIP.'
    }
    Get-FileHash -LiteralPath $setup, $zip |
        ForEach-Object { "$($_.Hash)  $([IO.Path]::GetFileName($_.Path))" } |
        Set-Content -LiteralPath (Join-Path $output 'SHA256SUMS.txt')
}
finally {
    if ($certificate) { Remove-Item -LiteralPath "Cert:\CurrentUser\My\$($certificate.Thumbprint)" }
    Remove-Item -LiteralPath $work -Recurse -Force
}
