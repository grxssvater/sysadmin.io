# Offboarding SPFx

The original web part lets operators select a directory user, queue an immediate or scheduled request, and view requests by status. The extracted presentation module shows how it identifies active requests and formats a scheduled UTC timestamp for a local date field. The fixture in the root test file covers a date that rolls over at midnight.

Run `node --test examples.test.mjs` from the repository root.

The `source/` folder includes the React component, web part entry point, manifest, and styles. Company-specific branding and configuration have been generalized. The standalone test exercises the presentation helpers.
