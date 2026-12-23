"""Offline offboarding notification definition with fictional bindings."""
import json

SITE_URL = "https://tenant.example.invalid/sites/Helpdesk"
SENDER = "helpdesk@example.com"
RECIPIENTS = "operator@example.com"
AUDIT_LIST_ID = "00000000-0000-0000-0000-000000000000"


def definition(team_parameters: dict) -> dict:
    # SharePoint Choice fields arrive as expanded objects.  Render their Value
    # rather than serialising the connector object into alerts.
    action = "@{coalesce(triggerBody()?['Action']?['Value'], triggerBody()?['Action'])}"
    action_expression = "coalesce(triggerBody()?['Action']?['Value'], triggerBody()?['Action'])"
    occurred = "@{convertTimeZone(coalesce(triggerBody()?['PerformedAt'], triggerBody()?['Created']), 'UTC', 'W. Central Africa Standard Time', 'dd MMM yyyy HH:mm:ss')}"
    employee = "@{triggerBody()?['EmployeeDisplayName']} (@{triggerBody()?['UserPrincipalName']})"
    performer = "@{triggerBody()?['PerformedBy']}"
    rows = (
        f"<tr><td><strong>Action</strong></td><td>{action}</td></tr>"
        f"<tr><td><strong>Offboarding reference</strong></td><td>@{{triggerBody()?['RequestId']}}</td></tr>"
        f"<tr><td><strong>Affected employee / record</strong></td><td>{employee}</td></tr>"
        f"<tr><td><strong>Details / change summary</strong></td><td>@{{triggerBody()?['Detail']}}</td></tr>"
        f"<tr><td><strong>Occurred</strong></td><td>{occurred}</td></tr>"
        f"<tr><td><strong>Performed by</strong></td><td>{performer}</td></tr>"
    )
    trigger = {
        "recurrence": {"frequency": "Minute", "interval": 1},
        "evaluatedRecurrence": {"frequency": "Minute", "interval": 1},
        "splitOn": "@triggerOutputs()?['body/value']",
        "type": "OpenApiConnection",
        "inputs": {
            "parameters": {"dataset": SITE_URL, "table": AUDIT_LIST_ID},
            "host": {"apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline", "connectionName": "shared_sharepointonline", "operationId": "GetOnNewItems"},
            "authentication": "@parameters('$authentication')",
        },
    }
    email = {
        "runAfter": {},
        "type": "OpenApiConnection",
        "inputs": {
            "parameters": {
                "emailMessage/MailboxAddress": SENDER,
                "emailMessage/To": RECIPIENTS,
                "emailMessage/Subject": f"@concat('Offboarding Centre: ', {action_expression}, ' — ', triggerBody()?['RequestId'])",
                "emailMessage/Body": f"<p>An Offboarding Centre audit event was recorded.</p><table style='border-collapse:collapse' border='1' cellpadding='6'>{rows}</table><p>This event was recorded by the Offboarding Centre audit log.</p>",
                "emailMessage/Importance": "Normal",
            },
            "host": {"apiId": "/providers/Microsoft.PowerApps/apis/shared_office365", "connectionName": "shared_office365", "operationId": "SharedMailboxSendEmailV2"},
            "authentication": "@parameters('$authentication')",
        },
    }
    teams = {
        "runAfter": {},
        "type": "OpenApiConnection",
        "inputs": {
            "parameters": {
                "poster": "Flow bot",
                "location": "Channel",
                "body/recipient/groupId": team_parameters["body/recipient/groupId"],
                "body/recipient/channelId": team_parameters["body/recipient/channelId"],
                "body/messageBody": f"<p><strong>Offboarding Centre: {action} — @{{triggerBody()?['RequestId']}}</strong></p><table style='border-collapse:collapse' border='1' cellpadding='6'>{rows}</table><p>This event was recorded by the Offboarding Centre audit log.</p>",
            },
            "host": {"apiId": "/providers/Microsoft.PowerApps/apis/shared_teams", "connectionName": "shared_teams", "operationId": "PostMessageToConversation"},
            "authentication": "@parameters('$authentication')",
        },
    }
    return {
        "$schema": "https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
        "contentVersion": "1.0.0.0",
        "parameters": {"$authentication": {"defaultValue": {}, "type": "SecureObject"}, "$connections": {"defaultValue": {}, "type": "Object"}},
        "triggers": {"When_an_offboarding_audit_event_is_created": trigger},
        "actions": {"Send_offboarding_change_email": email, "Post_offboarding_change_to_Teams": teams},
        "outputs": {},
    }


if __name__ == "__main__":
    print(json.dumps(definition({"body/recipient/groupId": "example-team", "body/recipient/channelId": "example-channel"}), indent=2))
