"""Offline definition generator. Connector bindings below are fictional."""
import json
from types import SimpleNamespace
from urllib.parse import quote


def flow_definition(args):
    item_url = (
        f"{args.site_url}/Lists/User%20Creation%20Requests/DispForm.aspx?ID="
        "@{triggerBody()?['ID']}"
    )
    body = (
        "<p>A new Microsoft 365 user creation request has been submitted.</p>"
        "<table style='border-collapse:collapse' border='1' cellpadding='6'>"
        "<tr><td><strong>First Name</strong></td><td>@{triggerBody()?['Title']}</td></tr>"
        "<tr><td><strong>Last Name</strong></td><td>@{triggerBody()?['LastName']}</td></tr>"
        "<tr><td><strong>Job Title</strong></td><td>@{triggerBody()?['JobTitle']}</td></tr>"
        "<tr><td><strong>Department</strong></td><td>@{triggerBody()?['Department']}</td></tr>"
        "<tr><td><strong>Phone Number</strong></td><td>@{triggerBody()?['PhoneNumber']}</td></tr>"
        "<tr><td><strong>Location</strong></td><td>@{triggerBody()?['Location']}</td></tr>"
        "<tr><td><strong>Subsidiary/Business Unit</strong></td><td>@{triggerBody()?['SubsidiaryBusinessUnit']}</td></tr>"
        "<tr><td><strong>Email Domain</strong></td><td>@{triggerBody()?['EmailDomain']?['Value']}</td></tr>"
        "<tr><td><strong>Supervisor</strong></td><td>@{triggerBody()?['Supervisor']?['DisplayName']} "
        "(@{triggerBody()?['Supervisor']?['Email']})</td></tr>"
        "<tr><td><strong>Direct Reports</strong></td><td>@{triggerBody()?['DirectReports']}</td></tr>"
        "<tr><td><strong>Requested By</strong></td><td>@{triggerBody()?['Author']?['DisplayName']} "
        "(@{triggerBody()?['Author']?['Email']})</td></tr>"
        "</table>"
        f"<p><a href='{item_url}'>Open this request in SharePoint</a></p>"
        "<p>The M365 user creation team should reply to this email thread with the created UPN "
        "and temporary password after completing the request.</p>"
    )

    definition = {
        "$schema": "https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
        "contentVersion": "1.0.0.0",
        "parameters": {
            "$authentication": {"defaultValue": {}, "type": "SecureObject"},
            "$connections": {"defaultValue": {}, "type": "Object"},
        },
        "triggers": {
            "When_an_item_is_created": {
                "recurrence": {"frequency": "Minute", "interval": 1},
                "evaluatedRecurrence": {"frequency": "Minute", "interval": 1},
                "splitOn": "@triggerOutputs()?['body/value']",
                "type": "OpenApiConnection",
                "inputs": {
                    "parameters": {"dataset": args.site_url, "table": args.list_id},
                    "host": {
                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
                        "connectionName": "shared_sharepointonline",
                        "operationId": "GetOnNewItems",
                    },
                    "authentication": "@parameters('$authentication')",
                },
            }
        },
        "actions": {
            "Send_single_email_from_shared_mailbox": {
                "runAfter": {},
                "type": "OpenApiConnection",
                "inputs": {
                    "parameters": {
                        "emailMessage/MailboxAddress": args.mailbox,
                        "emailMessage/To": (
                            "@concat(triggerBody()?['Author']?['Email'], ';', "
                            "triggerBody()?['Supervisor']?['Email'], ';', "
                            f"'{args.mailbox}')"
                        ),
                        "emailMessage/Subject": (
                            "@concat('New user creation request: ', "
                            "triggerBody()?['Title'], ' ', triggerBody()?['LastName'])"
                        ),
                        "emailMessage/Body": body,
                        "emailMessage/Importance": "Normal",
                    },
                    "host": {
                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                        "connectionName": "shared_office365",
                        "operationId": "SharedMailboxSendEmailV2",
                    },
                    "authentication": "@parameters('$authentication')",
                },
            }
        },
        "outputs": {},
    }

    connection_references = {
        "shared_sharepointonline": {
            "connectionName": args.sharepoint_connection,
            "source": "Embedded",
            "id": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
            "tier": "Standard",
            "apiName": "sharepointonline",
        },
        "shared_office365": {
            "connectionName": args.outlook_connection,
            "source": "Embedded",
            "id": "/providers/Microsoft.PowerApps/apis/shared_office365",
            "tier": "Standard",
            "apiName": "office365",
        },
    }
    return definition, connection_references

if __name__ == "__main__":
    settings = SimpleNamespace(
        site_url="https://tenant.example.invalid/sites/Helpdesk",
        list_id="00000000-0000-0000-0000-000000000000",
        mailbox="helpdesk@example.com",
        sharepoint_connection="example-sharepoint",
        outlook_connection="example-outlook",
    )
    print(json.dumps(flow_definition(settings), indent=2))
