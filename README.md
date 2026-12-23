# sysadmin.io

Work samples by Elijah Ojo covering Microsoft 365 administration, infrastructure automation, and internal IT tools. The repository contains adapted source, offline demos, and fictional fixtures.

| Project | My contribution | Sample |
| --- | --- | --- |
| [M365 Automation](m365-automation/) | Built Python onboarding and offboarding logic, reporting helpers, and PowerShell setup for Exchange tooling. | Identity rules, read-only export scripts, and offline flow generators. |
| [Offboarding SPFx](offboarding-spfx/) | Built a SharePoint web part for viewing and submitting immediate or scheduled offboarding requests. | SPFx web part source and tested request status and date handling. |
| [IT Asset Inventory SPFx](it-asset-inventory-spfx/) | Built the asset model and reference data used in a SharePoint inventory interface. | SPFx inventory source, fictional lookup values, and an asset-change notification generator. |
| [Interim IT Service Desk](interim-it-service-desk/) | Built workflow logic to calculate ticket response deadlines from configured working days. | Service Desk SPFx source and offline Power Automate action fragments. |
| [IT Asset Management](it-asset-management/) | Worked on inventory normalization and reconciliation for asset tracking. | Companion PowerShell example for the same Asset Inventory project. |
| [Institutional Memory SPFx](institutional-memory-spfx/) | Built dashboard reporting logic to read and aggregate SharePoint library and intake activity. | Dashboard and register web part source, plus tested pagination and reporting. |

## Run the samples

Use Python 3.10 or later, PowerShell 7, and Node.js 24 or later. No Microsoft 365 credentials are required for these commands.

```sh
python3 -m unittest discover -s m365-automation
python3 interim-it-service-desk/closure_window.py
pwsh -NoProfile -File it-asset-management/Compare-AssetInventory.ps1 -Register it-asset-management/register.csv -Observed it-asset-management/observed.csv
node --test examples.test.mjs
```

The SPFx folders are source walkthroughs. They require SPFx build configuration and fictional SharePoint lists to run in a tenant. Some service desk features also depend on templates omitted from these samples. The flow generators print offline definitions or action fragments with fictional connection bindings. The administration toolkit has separate setup instructions for read-only exports from a test tenant.

The GitHub Actions workflow verifies the offline samples without tenant credentials.
