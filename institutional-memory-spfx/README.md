# Institutional Memory SPFx

The dashboard source reads paginated SharePoint records and aggregates activity across document libraries and intake folders. It ignores folder rows and tracks counts for the current reporting day and week. The list identifier in the sample is a placeholder. The tests use a two-page mock response and do not call SharePoint.

Run `node --test examples.test.mjs` from the repository root.

The `dashboard-source/` and `registers-source/` folders show the dashboard and the intake, decision, ownership, handover, and metadata interfaces. The source walkthrough uses substituted manifest IDs and requires fresh list configuration in a demo tenant.
