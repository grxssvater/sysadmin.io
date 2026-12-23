# Interim IT Service Desk

The Power Automate sample calculates a response deadline for a resolved ticket. It generates candidate dates, filters them against the configured working days, and selects the requested number of working days after resolution. The sample also exposes a policy check based on the ticket and configured response window.

Run `python3 interim-it-service-desk/closure_window.py` from the repository root to print the action fragment. A full flow supplies the trigger and the `Closure_policy` action. The generator runs offline and does not deploy a flow.

Browse `spfx-source/` for the request views, ticket state, and operations and permissions components. This source walkthrough omits embedded company document templates. The mail retry example illustrates handling an uncertain send outcome without treating it as a confirmed failure.
