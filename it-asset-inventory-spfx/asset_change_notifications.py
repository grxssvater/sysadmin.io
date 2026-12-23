"""Offline inventory notification definition with fictional bindings."""
import json

SITE_URL = "https://tenant.example.invalid/sites/Helpdesk"
SENDER_MAILBOX = "helpdesk@example.com"
RECIPIENTS = "operator@example.com"
AUDIT_LIST_ID = "00000000-0000-0000-0000-000000000000"
TEAMS_GROUP_ID = "example-team"
TEAMS_CHANNEL_ID = "example-channel"
MENTION_RECIPIENTS = ("operator@example.com",)


def mention_actions():
    """Build one connector-supported user mention token action per recipient."""
    actions = {}
    for index, recipient in enumerate(MENTION_RECIPIENTS, start=1):
        action_name = f"Get_mention_token_{index:02d}"
        actions[action_name] = {
            "type": "OpenApiConnection",
            "inputs": {
                "parameters": {"userId": recipient},
                "host": {
                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_teams",
                    "connectionName": "shared_teams",
                    "operationId": "AtMentionUser",
                },
                "authentication": "@parameters('$authentication')",
            },
            "runAfter": {},
        }
    return actions


def definition():
    trigger = {
        "recurrence": {"frequency": "Minute", "interval": 1},
        "evaluatedRecurrence": {"frequency": "Minute", "interval": 1},
        "splitOn": "@triggerOutputs()?['body/value']",
        "type": "OpenApiConnection",
        "inputs": {"parameters": {"dataset": SITE_URL, "table": AUDIT_LIST_ID}, "host": {"apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline", "connectionName": "shared_sharepointonline", "operationId": "GetOnNewItems"}, "authentication": "@parameters('$authentication')"},
    }
    email = {
        "type": "OpenApiConnection",
        "inputs": {
            "parameters": {
                "emailMessage/MailboxAddress": SENDER_MAILBOX,
                "emailMessage/To": RECIPIENTS,
                "emailMessage/Subject": "@concat('IT Asset Inventory: ', triggerBody()?['Action'], ' — ', triggerBody()?['AssetId'])",
                "emailMessage/Body": "<p>An IT Asset Inventory action has occurred.</p><table style='border-collapse:collapse' border='1' cellpadding='6'><tr><td><strong>Action</strong></td><td>@{triggerBody()?['Action']}</td></tr><tr><td><strong>Asset</strong></td><td>@{triggerBody()?['AssetId']}</td></tr><tr><td><strong>Details</strong></td><td>@{triggerBody()?['ChangeSummary']}</td></tr><tr><td><strong>Occurred</strong></td><td>@{convertTimeZone(triggerBody()?['Created'],'UTC','W. Central Africa Standard Time','dd MMM yyyy HH:mm:ss')}</td></tr><tr><td><strong>Performed by</strong></td><td>@{triggerBody()?['Author']?['DisplayName']} (@{triggerBody()?['Author']?['Email']})</td></tr></table><p>Recorded by the IT Asset Inventory audit log.</p>",
                "emailMessage/Importance": "Normal",
            },
            "host": {"apiId": "/providers/Microsoft.PowerApps/apis/shared_office365", "connectionName": "shared_office365", "operationId": "SharedMailboxSendEmailV2"},
            "authentication": "@parameters('$authentication')",
        },
        "runAfter": {},
    }
    mentions = mention_actions()
    mention_tokens = " ".join(
        f"@{{outputs('Get_mention_token_{index:02d}')?['body/atMention']}}"
        for index in range(1, len(MENTION_RECIPIENTS) + 1)
    )
    teams = {
        "type": "OpenApiConnection",
        "inputs": {
            "parameters": {
                "poster": "Flow bot",
                "location": "Channel",
                "body/recipient/groupId": TEAMS_GROUP_ID,
                "body/recipient/channelId": TEAMS_CHANNEL_ID,
                "body/messageBody": f"<p>{mention_tokens}</p><p><strong>IT Asset Inventory: @{{triggerBody()?['Action']}} — @{{triggerBody()?['AssetId']}}</strong></p><table style='border-collapse:collapse' border='1' cellpadding='6'><tr><td><strong>Action</strong></td><td>@{{triggerBody()?['Action']}}</td></tr><tr><td><strong>Asset</strong></td><td>@{{triggerBody()?['AssetId']}}</td></tr><tr><td><strong>Details</strong></td><td>@{{triggerBody()?['ChangeSummary']}}</td></tr><tr><td><strong>Occurred</strong></td><td>@{{convertTimeZone(triggerBody()?['Created'],'UTC','W. Central Africa Standard Time','dd MMM yyyy HH:mm:ss')}}</td></tr><tr><td><strong>Performed by</strong></td><td>@{{triggerBody()?['Author']?['DisplayName']}} (@{{triggerBody()?['Author']?['Email']}})</td></tr></table><p>Recorded by the IT Asset Inventory audit log.</p>",
            },
            "host": {"apiId": "/providers/Microsoft.PowerApps/apis/shared_teams", "connectionName": "shared_teams", "operationId": "PostMessageToConversation"},
            "authentication": "@parameters('$authentication')",
        },
        "runAfter": {action_name: ["Succeeded"] for action_name in mentions},
    }
    return {
        "$schema": "https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
        "contentVersion": "1.0.0.0",
        "parameters": {"$authentication": {"defaultValue": {}, "type": "SecureObject"}, "$connections": {"defaultValue": {}, "type": "Object"}},
        "triggers": {"When_an_asset_audit_event_is_created": trigger},
        "actions": {"Notify_IT_asset_change": email, **mentions, "Post_IT_asset_change_to_Teams": teams},
        "outputs": {},
    }


if __name__ == "__main__":
    print(json.dumps(definition(), indent=2))
