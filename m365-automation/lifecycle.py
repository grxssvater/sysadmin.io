"""Reusable decision logic extracted from onboarding and offboarding scripts."""

import re


def normalize_name(value):
    if value is None:
        return ""

    value = str(value).strip().lower()
    value = re.sub(r"[^a-z0-9]", "", value)

    return value


def generate_unique_upn_from_set(existing_upns, first_name, last_name, domain):
    first = normalize_name(first_name)
    last = normalize_name(last_name)

    if not first or not last:
        raise ValueError("FirstName and LastName are required.")

    base_alias = f"{first[0]}.{last}"
    upn = f"{base_alias}@{domain}"

    if upn.lower() not in existing_upns:
        return upn, base_alias

    full_alias = f"{first}.{last}"
    full_upn = f"{full_alias}@{domain}"

    if full_upn.lower() not in existing_upns:
        return full_upn, full_alias

    counter = 1

    while counter <= 99:
        alias = f"{full_alias}{counter}"
        upn = f"{alias}@{domain}"

        if upn.lower() not in existing_upns:
            return upn, alias

        counter += 1

    raise RuntimeError(f"Could not generate unique UPN for {first_name} {last_name}.")


def assigned_license_sku_ids(user: dict) -> list[str]:
    return [
        license_item["skuId"]
        for license_item in user.get("assignedLicenses", [])
        if license_item.get("skuId")
    ]


def directly_assigned_license_sku_ids(user: dict) -> list[str]:
    """Return only licences that can be removed from the user object.

    Stale assignment-state entries absent from assignedLicenses are ignored.
    Group-assigned licences must be released by removing the user from their
    licensing group; attempting to remove them through assignLicense aborts
    the offboarding sequence with a Graph 400.
    """
    assigned_ids = set(assigned_license_sku_ids(user))
    return sorted(
        {
            assignment["skuId"]
            for assignment in user.get("licenseAssignmentStates", [])
            if assignment.get("skuId") in assigned_ids and not assignment.get("assignedByGroup")
        }
    )
