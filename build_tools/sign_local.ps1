<#
    Papyra - local code signing.

    Windows blocks unsigned executables with "Windows protected your PC -
    the publisher could not be verified".  Signing the app with a certificate
    this machine trusts removes that warning for you.

    This script:
      1. creates a self-signed code-signing certificate (once, reused after),
      2. trusts it for the CURRENT USER only,
      3. signs Papyra.exe and, if present, the Setup .exe.

    A self-signed certificate is trusted only on machines where it has been
    installed.  If you plan to share the app with other people, buy a real
    code-signing certificate from a CA and pass its .pfx with -PfxPath.

    Usage (from a normal PowerShell window, no admin needed):

        powershell -ExecutionPolicy Bypass -File build_tools\sign_local.ps1

    With a purchased certificate:

        powershell -ExecutionPolicy Bypass -File build_tools\sign_local.ps1 `
            -PfxPath C:\path\to\cert.pfx -PfxPassword 'secret'
#>
param(
    [string]$Subject     = "CN=Papyra",
    [string]$PfxPath     = "",
    [string]$PfxPassword = "",
    [string]$TimestampUrl = "http://timestamp.digicert.com"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)

function Find-SignTool {
    $candidates = Get-ChildItem -Path "${env:ProgramFiles(x86)}\Windows Kits\10\bin",
                                      "${env:ProgramFiles}\Windows Kits\10\bin" `
                                -Filter signtool.exe -Recurse -ErrorAction SilentlyContinue |
                  Where-Object { $_.FullName -match "x64" } |
                  Sort-Object FullName -Descending
    if ($candidates) { return $candidates[0].FullName }
    $onPath = Get-Command signtool.exe -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }
    return $null
}

# ---------------------------------------------------------------- certificate
if ($PfxPath) {
    Write-Host "Using certificate file: $PfxPath"
    $securePwd = ConvertTo-SecureString -String $PfxPassword -Force -AsPlainText
    $cert = Import-PfxCertificate -FilePath $PfxPath `
                -CertStoreLocation Cert:\CurrentUser\My -Password $securePwd
} else {
    $cert = Get-ChildItem Cert:\CurrentUser\My |
            Where-Object { $_.Subject -eq $Subject -and $_.NotAfter -gt (Get-Date) } |
            Select-Object -First 1
    if (-not $cert) {
        Write-Host "Creating a self-signed code-signing certificate ($Subject)..."
        $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $Subject `
                    -CertStoreLocation Cert:\CurrentUser\My `
                    -KeyUsage DigitalSignature -KeyLength 3072 `
                    -NotAfter (Get-Date).AddYears(5)
    } else {
        Write-Host "Reusing existing certificate: $($cert.Thumbprint)"
    }

    # trust it for this user, so Windows stops calling the publisher unknown
    foreach ($store in @("Root", "TrustedPublisher")) {
        $s = New-Object System.Security.Cryptography.X509Certificates.X509Store($store, "CurrentUser")
        $s.Open("ReadWrite")
        if (-not ($s.Certificates | Where-Object Thumbprint -eq $cert.Thumbprint)) {
            Write-Host "Adding the certificate to CurrentUser\$store ..."
            $s.Add($cert)
        }
        $s.Close()
    }
}

# ------------------------------------------------------------------- signing
$targets = @()
foreach ($candidate in @("dist\Papyra.exe", "dist\Papyra\Papyra.exe")) {
    $exe = Join-Path $root $candidate
    if (Test-Path $exe) { $targets += $exe }
}
Get-ChildItem (Join-Path $root "installer\Output") -Filter *.exe -ErrorAction SilentlyContinue |
    ForEach-Object { $targets += $_.FullName }

if (-not $targets) {
    Write-Warning "Nothing to sign - run build.bat first."
    exit 1
}

$signtool = Find-SignTool
foreach ($t in $targets) {
    Write-Host "Signing $t"
    if ($signtool) {
        & $signtool sign /fd SHA256 /sha1 $cert.Thumbprint /tr $TimestampUrl /td SHA256 $t
        if ($LASTEXITCODE -ne 0) {
            Write-Warning "signtool could not timestamp; signing without a timestamp."
            & $signtool sign /fd SHA256 /sha1 $cert.Thumbprint $t
        }
    } else {
        # no Windows SDK installed - PowerShell can sign on its own
        $r = Set-AuthenticodeSignature -FilePath $t -Certificate $cert `
                -HashAlgorithm SHA256 -TimestampServer $TimestampUrl
        Write-Host "  status: $($r.Status)"
    }
}

Write-Host ""
Write-Host ""
foreach ($t in $targets) {
    $sig = Get-AuthenticodeSignature -FilePath $t
    Write-Host ("{0}`n  status : {1}`n  signer : {2}" -f `
        $t, $sig.Status, $sig.SignerCertificate.Subject)
}

Write-Host ""
Write-Host "Signed. What this does and does not do:"
Write-Host "  * On THIS machine the publisher now shows as Papyra instead of"
Write-Host "    Unknown, because the certificate was added to your own"
Write-Host "    CurrentUser trust stores."
Write-Host "  * On anyone else's machine it changes nothing. A self-signed"
Write-Host "    certificate is not trusted anywhere it has not been installed,"
Write-Host "    and SmartScreen will still warn them."
Write-Host "  * Smart App Control blocks it either way. Only a certificate"
Write-Host "    from a CA that Microsoft already knows satisfies that."
