import argparse
import sys
from pathlib import Path
import pandas as pd

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import LOG_DIR, identity_app_config
from modules.graph_client import GraphClient
from modules.logger import get_logger
from modules.reporting import default_report_path, save_dataframe


logger = get_logger("identity_export_domains", LOG_DIR)


def parse_args():
    parser = argparse.ArgumentParser(description="Export tenant domains from Graph.")
    parser.add_argument(
        "--report-file",
        type=Path,
        default=default_report_path("identity", "tenant_domains"),
    )
    return parser.parse_args()


def main():
    args = parse_args()
    client = GraphClient(identity_app_config())
    domains = client.paginate(
        "/domains?$select=id,isVerified,isDefault,isInitial,authenticationType,supportedServices"
    )

    rows = [
        {
            "id": domain.get("id"),
            "isVerified": domain.get("isVerified"),
            "isDefault": domain.get("isDefault"),
            "isInitial": domain.get("isInitial"),
            "authenticationType": domain.get("authenticationType"),
            "supportedServices": ",".join(domain.get("supportedServices", [])),
        }
        for domain in domains
    ]

    report_file = save_dataframe(pd.DataFrame(rows), args.report_file)
    logger.info(f"Exported {len(rows)} domains to {report_file}")


if __name__ == "__main__":
    main()
