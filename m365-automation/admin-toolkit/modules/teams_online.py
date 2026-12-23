"""Teams app-only connection commands without a platform-specific certificate store."""

from modules.config import WorkloadAppConfig
from modules.powershell_runner import ps_quote


def teams_online_connection_script(config: WorkloadAppConfig) -> str:
    if config.certificate_path:
        return f"""
$certificatePath = $env:TEAMS_CERT_PATH
if (-not (Test-Path -LiteralPath $certificatePath)) {{ throw 'Teams certificate file is unavailable.' }}
$flags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet
# macOS does not implement EphemeralKeySet for PFX import. Use the supported
# default import there, and dispose the in-process certificate after disconnect.
if ([System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::OSX)) {{
    $flags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::DefaultKeySet
}}
$teamsCertificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
    [IO.File]::ReadAllBytes($certificatePath), $env:TEAMS_CERT_PASSWORD, $flags
)
if (-not $teamsCertificate.HasPrivateKey) {{ throw 'Teams certificate does not contain a private key.' }}
if ($env:TEAMS_CERT_THUMBPRINT -and $teamsCertificate.Thumbprint -ne $env:TEAMS_CERT_THUMBPRINT.Replace(' ','')) {{
    throw 'Teams certificate thumbprint does not match the configured certificate.'
}}
Connect-MicrosoftTeams -ApplicationId {ps_quote(config.client_id)} -TenantId {ps_quote(config.tenant_id)} -Certificate $teamsCertificate -LogLevel None -ErrorAction Stop | Out-Null
""".strip()
    if config.certificate_thumbprint:
        return f"Connect-MicrosoftTeams -ApplicationId {ps_quote(config.client_id)} -TenantId {ps_quote(config.tenant_id)} -CertificateThumbprint {ps_quote(config.certificate_thumbprint)} -LogLevel None -ErrorAction Stop | Out-Null"
    raise ValueError("Teams requires a certificate file or certificate thumbprint.")
