#requires -Version 7.4
[CmdletBinding()]
param(
    [string]$InnoSetup = 'ISCC.exe',
    [string]$SignTool = 'signtool.exe',
    [ValidatePattern('^[0-9A-Fa-f]{40}$')]
    [string]$CertificateThumbprint,
    [switch]$AllowSelfSigned
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true

Push-Location -LiteralPath $PSScriptRoot
try {
    $project = Join-Path $PSScriptRoot 'QuickFolders.csproj'
    $compiler = (Get-Command $InnoSetup -CommandType Application).Source
    $version = (dotnet msbuild $project -nologo -getProperty:Version).Trim()
    if ($version -notmatch '^\d+\.\d+\.\d+\.\d+$') {
        throw "Expected a four-part application version, found '$version'."
    }

    $buildId = [guid]::NewGuid().ToString('N')
    $staging = Join-Path $PSScriptRoot "artifacts/staging/$buildId"
    $publish = Join-Path $staging 'publish'
    $candidate = Join-Path $staging 'candidate'
    $releaseRoot = Join-Path $PSScriptRoot "artifacts/release/$version"
    $release = Join-Path $releaseRoot $buildId
    $installer = Join-Path $candidate 'QuickFolders-Setup.exe'
    $portable = Join-Path $candidate 'QuickFolders.exe'

    $signArguments = @()
    $compilerArguments = @('/Qp', "/O$candidate", "/DAppVersion=$version", "/DAppExecutable=$portable")
    if ($CertificateThumbprint) {
        $signer = (Get-Command $SignTool -CommandType Application).Source
        $certificate = Get-Item -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint"
        $selfSigned = $certificate.Subject -ceq $certificate.Issuer
        if ($selfSigned -and !$AllowSelfSigned) {
            throw 'Pass -AllowSelfSigned only when using an explicitly selected self-signed certificate.'
        }
        $signArguments = @('sign', '/s', 'My', '/sha1', $CertificateThumbprint, '/fd', 'SHA256', '/tr', 'http://timestamp.digicert.com', '/td', 'SHA256')
        # Inno Setup replaces $q with quotes and $f with the file it needs signed.
        $innoSignCommand = ('/Srelease=$q{0}$q {1} $f' -f $signer, ($signArguments -join ' '))
        $compilerArguments += @('/DSignRelease', $innoSignCommand)
    }

    $publishArguments = @(
        'publish', $project, '-c', 'Release', '-r', 'win-x86', '--self-contained',
        '-p:PublishSingleFile=true', '-p:IncludeNativeLibrariesForSelfExtract=true',
        '-p:EnableCompressionInSingleFile=true', '-p:DebugType=None', '-o', $publish
    )
    dotnet @publishArguments

    New-Item -ItemType Directory -Force -Path $candidate | Out-Null
    Move-Item -LiteralPath (Join-Path $publish 'QuickFolders.exe') -Destination $portable
    if ($CertificateThumbprint) {
        & $signer @signArguments $portable
    }
    & $compiler @compilerArguments (Join-Path $PSScriptRoot 'installer.iss')

    if ($CertificateThumbprint) {
        foreach ($file in $installer, $portable) {
            $verification = @{
                Path = $file
                CertificateThumbprint = $CertificateThumbprint
                AllowSelfSigned = $AllowSelfSigned
            }
            $signature = & (Join-Path $PSScriptRoot 'verify-signature.ps1') @verification
            Write-Host "Verified $($signature.trust) signature for $(Split-Path -Leaf $file)"
        }
    }

    $installer, $portable | ForEach-Object {
        $hash = (Get-FileHash -LiteralPath $_ -Algorithm SHA512).Hash.ToLowerInvariant()
        "$hash  $(Split-Path -Leaf $_)"
    } | Set-Content -LiteralPath (Join-Path $candidate 'QuickFolders.sha512') -Encoding ascii
    New-Item -ItemType Directory -Force -Path $releaseRoot | Out-Null
    Move-Item -LiteralPath $candidate -Destination $release
    Write-Host "QuickFolders $version artifacts are in $release"
}
finally {
    Pop-Location
}
