import unittest
from lifecycle import directly_assigned_license_sku_ids, generate_unique_upn_from_set


class LifecycleTests(unittest.TestCase):
    def test_onboarding_avoids_existing_aliases(self):
        existing = {"a.reader@example.com", "alex.reader@example.com"}
        self.assertEqual(
            generate_unique_upn_from_set(existing, "Alex", "Reader", "example.com"),
            ("alex.reader1@example.com", "alex.reader1"),
        )

    def test_offboarding_only_selects_current_direct_licenses(self):
        user = {
            "assignedLicenses": [{"skuId": "direct"}, {"skuId": "group"}],
            "licenseAssignmentStates": [
                {"skuId": "direct"},
                {"skuId": "obsolete"},
                {"skuId": "group", "assignedByGroup": "example-group"},
            ],
        }
        self.assertEqual(directly_assigned_license_sku_ids(user), ["direct"])


if __name__ == "__main__":
    unittest.main()
