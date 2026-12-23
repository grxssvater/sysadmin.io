import argparse
import sys
from pathlib import Path
import pandas as pd

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import LOG_DIR, exchange_app_config
from modules.logger import get_logger
from modules.powershell_runner import parse_json_output, ps_quote, run_powershell
from modules.reporting import default_report_path, save_dataframe


logger = get_logger("exchange_export_distribution_group_members", LOG_DIR)


def parse_args():
    parser = argparse.ArgumentParser(description="Export distribution group members.")
    parser.add_argument("--identity", required=True)
    parser.add_argument(
        "--report-file",
        type=Path,
        default=default_report_path("exchange", "distribution_group_members"),
    )
    return parser.parse_args()


def main():
    args = parse_args()
    config = exchange_app_config()
    script = f"""
$ErrorActionPreference = "Stop"
Import-Module ExchangeOnlineManagement
Connect-ExchangeOnline -AppId {ps_quote(config.client_id)} -CertificateThumbprint {ps_quote(config.certificate_thumbprint)} -Organization {ps_quote(config.organization)} -ShowBanner:$false
$json = Get-DistributionGroupMember -Identity {ps_quote(args.identity)} -ResultSize Unlimited |
    Select-Object Name,PrimarySmtpAddress,RecipientType |
    ConvertTo-Json -Depth 4
"__M365_JSON_START__"
$json
"__M365_JSON_END__"
Disconnect-ExchangeOnline -Confirm:$false
"""
    result = run_powershell(script, timeout=600, use_windows_powershell=True)
    rows = parse_json_output(result)
    report_file = save_dataframe(pd.DataFrame(rows), args.report_file)
    logger.info(f"Exported {len(rows)} members to {report_file}")


if __name__ == "__main__":
    main()
