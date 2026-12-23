# Microsoft 365 automation

These excerpts show how the onboarding and offboarding tools make decisions before calling Microsoft Graph. The onboarding helper generates a unique user principal name from existing aliases. The offboarding helper intersects current licenses with direct assignments so stale or inherited license entries are not submitted for removal.

The source also includes country code normalization, Microsoft 365 product names, report filename generation, and PowerShell setup routines for Exchange Online and SharePoint tooling. The setup routines are intended for a PowerShell runner with access to PowerShell Gallery. The offline suite exercises the identity rules without installing modules or connecting to Microsoft 365.

From the repository root, run `python3 -m unittest discover -s m365-automation`.

The [administration toolkit](admin-toolkit/) includes read-only export commands for Identity, Exchange, SharePoint, and Teams. The `power-automate/` scripts generate fictional Microsoft 365 request and offboarding notification definitions as JSON.

The [offline operations lab](operations-lab/) illustrates preflight checks with 66 fictional scenarios. The administration toolkit also includes a read-only Intune policy assignment check and a reusable Microsoft 365 SKU classification helper.
