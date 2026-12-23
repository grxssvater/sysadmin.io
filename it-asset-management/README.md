# IT Asset Management

This companion to the [IT Asset Inventory project](../it-asset-inventory-spfx/) uses the same inventory workflow as its example. The offline PowerShell demo illustrates comparing an asset register to a separate device export. It normalizes serial numbers for comparison and flags duplicates, devices missing from the export, and devices present only in the export. Input CSVs contain fictional serials and models.

From the repository root, run:

```sh
pwsh -NoProfile -File it-asset-management/Compare-AssetInventory.ps1 -Register it-asset-management/register.csv -Observed it-asset-management/observed.csv
```
