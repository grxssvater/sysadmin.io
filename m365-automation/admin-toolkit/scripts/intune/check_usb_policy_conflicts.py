import argparse
import json
import sys
from pathlib import Path

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import identity_app_config
from modules.graph_client import GraphClient

KEYWORDS = [
    "usb",
    "removable",
    "storage",
    "device control",
    "denyread",
    "deny read",
    "removabledisks",
    "removable disks",
]


def parse_args():
    parser = argparse.ArgumentParser(
        description="Check classic Intune device configurations assigned to a group for possible USB/removable-storage conflicts."
    )
    parser.add_argument("--group-id", required=True)
    return parser.parse_args()


def has_group_assignment(client: GraphClient, policy_id: str, group_id: str) -> bool:
    assignments = client.get(
        f"/deviceManagement/deviceConfigurations/{policy_id}/assignments"
    ).get("value", [])
    for assignment in assignments:
        target = assignment.get("target", {})
        if target.get("groupId", "").casefold() == group_id.casefold():
            return True
    return False


def searchable_text(policy: dict) -> str:
    return json.dumps(policy, default=str).casefold()


def main():
    args = parse_args()
    client = GraphClient(identity_app_config())
    group = client.get(f"/groups/{args.group_id}?$select=id,displayName")
    print(f"Target group: {group.get('displayName')} ({args.group_id})")

    policies = client.paginate("/deviceManagement/deviceConfigurations")
    assigned = []
    likely_conflicts = []

    for policy in policies:
        policy_id = policy.get("id")
        if not policy_id:
            continue
        if not has_group_assignment(client, policy_id, args.group_id):
            continue

        assigned.append(policy)
        text = searchable_text(policy)
        if any(keyword in text for keyword in KEYWORDS):
            likely_conflicts.append(policy)

    print(f"Device configuration policies assigned to group: {len(assigned)}")
    for policy in assigned:
        print(
            "ASSIGNED | "
            f"{policy.get('displayName')} | "
            f"{policy.get('@odata.type')} | "
            f"{policy.get('id')}"
        )

    print(f"Potential USB/removable-storage conflicts: {len(likely_conflicts)}")
    for policy in likely_conflicts:
        print(
            "POTENTIAL_CONFLICT | "
            f"{policy.get('displayName')} | "
            f"{policy.get('@odata.type')} | "
            f"{policy.get('id')}"
        )


if __name__ == "__main__":
    main()
