import argparse
import sys
from pathlib import Path
import pandas as pd

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import LOG_DIR, sharepoint_admin_app_config
from modules.logger import get_logger
from modules.powershell_runner import parse_json_output, ps_quote, run_powershell
from modules.reporting import default_report_path, save_dataframe


logger = get_logger("sharepoint_export_tenant_sites", LOG_DIR)


def parse_args():
    parser = argparse.ArgumentParser(
        description="Export SharePoint Online tenant sites using certificate auth."
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        help="Optional maximum number of sites to export. 0 means all sites.",
    )
    parser.add_argument(
        "--report-file",
        type=Path,
        default=default_report_path("sharepoint", "tenant_sites"),
    )
    return parser.parse_args()


def main():
    args = parse_args()
    config = sharepoint_admin_app_config()
    limit_clause = "" if args.limit <= 0 else f" | Select-Object -First {args.limit}"
    if config.certificate_path and config.certificate_password:
        cert_setup = ""
        cert_auth = (
            f"-CertificatePath {ps_quote(config.certificate_path)} "
            f"-CertificatePassword (ConvertTo-SecureString $env:SHAREPOINT_CERT_PASSWORD -AsPlainText -Force)"
        )
    else:
        cert_setup = (
            "$cert = Get-ChildItem Cert:\\CurrentUser\\My, Cert:\\LocalMachine\\My | "
            f"Where-Object Thumbprint -eq {ps_quote(config.certificate_thumbprint)} | "
            "Select-Object -First 1\n"
            "if (-not $cert) { throw 'SharePoint certificate was not found in CurrentUser or LocalMachine stores.' }"
        )
        cert_auth = "-Certificate $cert"
    script = f"""
$ErrorActionPreference = "Stop"
Import-Module Microsoft.Online.SharePoint.PowerShell
{cert_setup}
Connect-SPOService -Url {ps_quote(config.admin_url)} -ClientId {ps_quote(config.client_id)} -TenantId {ps_quote(config.tenant_id)} {cert_auth}
$json = Get-SPOSite -Limit All{limit_clause} |
    Select-Object Url,Title,Owner,Template,Status,StorageUsageCurrent,StorageQuota,SharingCapability,LastContentModifiedDate |
    ConvertTo-Json -Depth 4
"__M365_JSON_START__"
$json
"__M365_JSON_END__"
Disconnect-SPOService
"""
    result = run_powershell(script, timeout=900)
    rows = parse_json_output(result)
    report_file = save_dataframe(pd.DataFrame(rows), args.report_file)
    logger.info(f"Exported {len(rows)} SharePoint sites to {report_file}")


if __name__ == "__main__":
    main()
