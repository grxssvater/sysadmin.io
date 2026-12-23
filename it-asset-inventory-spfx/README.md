# IT Asset Inventory SPFx

This source sample contains the TypeScript data model and reference values for an asset inventory web part. The model tracks lifecycle status, locations, assignment fields, and source rows so an operator can trace imported records. The organization, location, and supplier lookup values are fictional.

The `source/` folder shows the React web part, SharePoint data service, and directory lookup. Run `python3 it-asset-inventory-spfx/asset_change_notifications.py` from the root to generate an offline notification definition. For a fictional asset reconciliation run, see [IT Asset Management](../it-asset-management/).
