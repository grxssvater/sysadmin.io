"""Model administrative requests offline using fictional resource IDs."""

import argparse
import json
from pathlib import Path

STEPS = {
    "booking-preview": ("Check the room and time slot", "Prepare a reservation draft"),
    "message-cleanup-preview": ("Find messages that match the fictional filter", "Review the exact match list"),
    "archive-preview": ("Check the account status", "Propose a display-name change"),
    "offboarding-preview": ("Verify the account", "Plan sign-in disablement", "Plan license and group cleanup"),
    "account-retirement-preview": ("Verify ownership and retention", "Request approval for retirement"),
    "guest-invite-preview": ("Validate the sponsor and address", "Prepare the guest invitation"),
    "domain-migration-preview": ("Check the target domain", "Detect alias collisions", "Prepare a migration plan"),
    "onboarding-preview": ("Validate required fields", "Reserve a unique sign-in name", "Prepare license and group assignments"),
    "sso-preview": ("Check the application and redirect URI", "Prepare a change request"),
    "authentication-recovery-preview": ("Verify identity through the approved service desk process", "Route the request to an authorized operator"),
    "guest-access-review": ("Verify the sponsor and guest", "Prepare an access removal proposal"),
    "app-owner-review": ("Verify current owners", "Check that another owner would remain", "Prepare an owner change proposal"),
    "environment-separation-preview": ("Compare staging and production dependencies", "Prepare independent configuration records"),
    "license-change-preview": ("Check current assignments and available capacity", "Prepare the license change"),
    "site-access-review": ("Check the site and the permission scope", "Prepare the membership change"),
    "staff-profile-preview": ("Validate the fictional profile attributes", "Prepare a proposed profile update"),
    "site-setup-preview": ("Check the fictional site and owners", "Prepare a provisioning checklist"),
    "service-contract-preview": ("Validate the incoming request", "Return an example receipt"),
}


def evaluate(case):
    """Return a plan without making changes, including when validation succeeds."""
    operation = case["operation"]
    if operation not in STEPS:
        raise ValueError(f"Unknown operation {operation}")
    if not case["resource"].startswith("DEMO-"):
        raise ValueError("Only fictional DEMO resources are accepted.")
    gates = case["checks"]
    if not gates or any(type(value) is not bool for value in gates.values()):
        raise ValueError("Provide one or more boolean checks.")
    failed_checks = [name for name, passed in gates.items() if not passed]
    return {
        "scenario": case["id"],
        "operation": operation,
        "status": "blocked" if failed_checks else "ready_for_review",
        "failed_checks": failed_checks,
        "proposed_steps": [] if failed_checks else list(STEPS[operation]),
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--cases", type=Path, default=Path(__file__).with_name("scenarios.json"))
    args = parser.parse_args()
    cases = json.loads(args.cases.read_text(encoding="utf-8"))
    print(json.dumps([evaluate(item) for item in cases], indent=2))


if __name__ == "__main__":
    main()
