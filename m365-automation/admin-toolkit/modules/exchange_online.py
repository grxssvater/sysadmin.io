"""Build Exchange Online app-only connection commands for any runner OS."""

from modules.config import WorkloadAppConfig
from modules.powershell_runner import ps_quote


def exchange_online_connection_script(config: WorkloadAppConfig) -> str:
    """Return a Connect-ExchangeOnline command without exposing PFX secrets."""
    if config.certificate_path:
        if not config.certificate_password:
            raise ValueError(
                "EXCHANGE_CERT_PASSWORD is required when EXCHANGE_CERT_PATH is set."
            )
        return f"""
$certificatePassword = ConvertTo-SecureString $env:EXCHANGE_CERT_PASSWORD -AsPlainText -Force
Connect-ExchangeOnline -AppId {ps_quote(config.client_id)} -CertificateFilePath {ps_quote(config.certificate_path)} -CertificatePassword $certificatePassword -Organization {ps_quote(config.organization or '')} -ShowBanner:$false
""".strip()

    if config.certificate_thumbprint:
        return (
            "Connect-ExchangeOnline "
            f"-AppId {ps_quote(config.client_id)} "
            f"-CertificateThumbprint {ps_quote(config.certificate_thumbprint)} "
            f"-Organization {ps_quote(config.organization or '')} "
            "-ShowBanner:$false"
        )

    raise ValueError(
        "Exchange Online auth requires EXCHANGE_CERT_PATH or "
        "EXCHANGE_CERT_THUMBPRINT."
    )
