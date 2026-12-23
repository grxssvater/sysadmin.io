import argparse
import sys
from pathlib import Path
import pandas as pd

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.teams_online import teams_online_connection_script
from modules.config import LOG_DIR, teams_app_config
from modules.logger import get_logger
from modules.powershell_runner import parse_json_output, ps_quote, run_powershell
from modules.reporting import default_report_path, save_dataframe


logger = get_logger("teams_export_team_members", LOG_DIR)


def parse_args():
    parser = argparse.ArgumentParser(description="Export members of a Microsoft Team.")
    parser.add_argument("--team-id", required=True, help="Team GroupId.")
    parser.add_argument(
        "--report-file",
        type=Path,
        default=default_report_path("teams", "team_members"),
    )
    return parser.parse_args()


def main():
    args = parse_args()
    config = teams_app_config()
    script = f"""
$ErrorActionPreference = "Stop"
Import-Module MicrosoftTeams
{teams_online_connection_script(config)}
try {{
$json = Get-TeamUser -GroupId {ps_quote(args.team_id)} |
    Select-Object User,Name,Role |
    ConvertTo-Json -Depth 4
"__M365_JSON_START__"
$json
"__M365_JSON_END__"
}} finally {{
    Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
    if ($teamsCertificate) {{ $teamsCertificate.Dispose() }}
}}
"""
    result = run_powershell(script, timeout=900)
    rows = parse_json_output(result)

    report_file = save_dataframe(pd.DataFrame(rows), args.report_file)
    logger.info(f"Exported {len(rows)} team members to {report_file}")


if __name__ == "__main__":
    main()
