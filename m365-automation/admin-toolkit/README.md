# Administration toolkit

These scripts export domain settings, guest users, distribution group membership,
SharePoint list and site inventory, SharePoint permissions, and Teams membership.
They use workload-specific app configuration and write local reports.

From this folder, create a virtual environment and install `requirements.txt`.
Start with `python scripts/identity/export_domains.py --help`. To run a real
export, use a test tenant and a secret manager that injects configuration into
the process. The configuration module expects its managed-process marker and
the appropriate app and tenant variables. For Identity these are
`AGENT_SECRETS_ACTIVE`, `TENANT_ID`, `IDENTITY_CLIENT_ID`, and
`IDENTITY_CLIENT_SECRET`. Exchange, SharePoint, and Teams have separate app
and certificate settings in `modules/config.py`. Keep any resulting exports
outside version control. Authentication and data reads require tenant access.
