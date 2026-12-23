"""Power Automate action fragment for a ticket response deadline."""
import json


def after(*names):
    return {name: ["Succeeded"] for name in names}


def compose(expression, depends=()):
    return {"type": "Compose", "inputs": expression, "runAfter": after(*depends)}


def condition(expression, actions, depends=()):
    return {"type": "If", "expression": expression, "actions": actions,
            "else": {"actions": {}}, "runAfter": after(*depends)}


POLICY = "outputs('Closure_policy')"


def calendar_available(inventory):
    return any(item['List'] == CALENDAR for item in inventory['Lists'])


def policy_applies(ticket_id):
    return (
        f"and(equals({POLICY}?['ClosureEnabled'],true),"
        f"greaterOrEquals(coalesce({POLICY}?['ResponseDays'],0),1),lessOrEquals(coalesce({POLICY}?['ResponseDays'],0),20),"
        f"isInt(string({POLICY}?['ResponseDays'])),not(empty({POLICY}?['WorkingDays'])),"
        f"or(equals(coalesce({POLICY}?['PilotTicketId'],0),0),equals({POLICY}?['PilotTicketId'],{ticket_id})))"
    )


def deadline_actions(prefix, resolved_at, ticket_id, depends):
    """Count subsequent UTC+01:00 working dates, preserving the resolution's local time."""
    start = f"{prefix}_response_window"
    candidates = f"{prefix}_candidate_dates"
    working = f"{prefix}_working_dates"
    deadline = f"{prefix}_deadline"
    utc = f"addDays({resolved_at},item())"
    local = f"addHours({utc},1)"
    weekday = f"split(replace({POLICY}?['WorkingDays'],' ',''),',')"
    actions = {
        candidates: {'type': 'Select', 'runAfter': {}, 'inputs': {
            'from': '@range(1,140)', 'select': {
                'Utc': '@' + utc, 'Weekday': f"@string(dayOfWeek({local}))"
            }}},
        working: {'type': 'Query', 'runAfter': after(candidates), 'inputs': {
            'from': f"@body('{candidates}')",
            'where': f"@contains({weekday},item()?['Weekday'])"}},
        deadline: compose(
            f"@if(greaterOrEquals(length(body('{working}')),int({POLICY}?['ResponseDays'])),"
            f"first(skip(body('{working}'),sub(int({POLICY}?['ResponseDays']),1)))?['Utc'],null)",
            depends=(working,))
    }
    gate = f"@and({policy_applies(ticket_id)},not(empty({resolved_at})))"
    return {start: condition(gate, actions, depends=depends)}, start, f"outputs('{deadline}')"



if __name__ == "__main__":
    actions, _, _ = deadline_actions("demo", "triggerBody()?['resolvedAt']", "42", ())
    print(json.dumps(actions, indent=2))
