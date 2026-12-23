import argparse
import sys
from pathlib import Path
import pandas as pd

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import LOG_DIR, env_value, sharepoint_admin_app_config
from modules.logger import get_logger
from modules.powershell_runner import parse_json_output, ps_quote, run_powershell
from modules.reporting import default_report_path, save_dataframe


logger = get_logger("sharepoint_export_site_permissions", LOG_DIR)


def parse_args():
    parser = argparse.ArgumentParser(description="Export SharePoint site permissions.")
    parser.add_argument("--site-url", default=None)
    parser.add_argument(
        "--report-file",
        type=Path,
        default=default_report_path("sharepoint", "site_permissions"),
    )
    return parser.parse_args()


def main():
    args = parse_args()
    args.site_url = args.site_url or env_value("SHAREPOINT_SITE_URL")
    if not args.site_url:
        raise ValueError("Provide --site-url or set SHAREPOINT_SITE_URL in the managed environment.")

    config = sharepoint_admin_app_config()
    cert_auth = (
        f"-CertificatePath {ps_quote(config.certificate_path)} "
        f"-CertificatePassword (ConvertTo-SecureString $env:SHAREPOINT_CERT_PASSWORD -AsPlainText -Force)"
        if config.certificate_path and config.certificate_password
        else f"-Thumbprint {ps_quote(config.certificate_thumbprint)}"
    )
    script = f"""
$ErrorActionPreference = "Stop"
Import-Module PnP.PowerShell
Connect-PnPOnline -Url {ps_quote(args.site_url)} -ClientId {ps_quote(config.client_id)} -Tenant {ps_quote(config.tenant_id)} {cert_auth}
$json = Get-PnPUser |
    Select-Object Title,LoginName,Email,IsSiteAdmin,PrincipalType |
    ConvertTo-Json -Depth 4
"__M365_JSON_START__"
$json
"__M365_JSON_END__"
Disconnect-PnPOnline
"""
    result = run_powershell(script, timeout=900)
    rows = parse_json_output(result)

    report_file = save_dataframe(pd.DataFrame(rows), args.report_file)
    logger.info(f"Exported {len(rows)} site permissions to {report_file}")


if __name__ == "__main__":
    main()
