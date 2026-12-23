"""Offline Power Automate expressions for service desk notifications."""
import json


def is_out_of_hours(src):
    wat_time = f"convertTimeZone(coalesce({src}?['Created'],utcNow()),'UTC','W. Central Africa Standard Time')"
    wat_day = f"dayOfWeek({wat_time})"
    wat_hour = f"int(formatDateTime({wat_time},'HH'))"
    return f"or(equals({wat_day},0),equals({wat_day},6),less({wat_hour},8),greaterOrEquals({wat_hour},17))"


def notification_subject(src):
    ooh = is_out_of_hours(src)
    priority_tag = (
        f"if(equals({src}?['Priority'],'P1'),if({ooh},'[OUT-OF-HOURS P1 URGENT] [P1 - Critical] ','[P1 - Critical] '),"
        f"if(equals({src}?['Priority'],'P2'),'[P2 - High] ',"
        f"''))"
    )
    lifecycle_title = (
        f"if(equals({src}?['Status'],'Pending Approval'),concat('[REMINDER] Service desk approval pending: ',{src}?['TicketNumber']),"
        f"if(and(equals({src}?['Status'],'New'),equals({src}?['ApprovalDecision'],'Approved')),concat('Service desk request approved: ',{src}?['TicketNumber']),"
        f"if(and(equals({src}?['Status'],'Rejected'),equals({src}?['ApprovalDecision'],'Rejected')),concat('Service desk request rejected: ',{src}?['TicketNumber']),"
        f"if(equals({src}?['Status'],'Rejected'),concat('Service desk request rejected: ',{src}?['TicketNumber']),"
        f"if(equals({src}?['Status'],'New'),concat('Service desk receipt: ',{src}?['TicketNumber']),"
        f"if(equals({src}?['Status'],'Assigned'),concat('Service desk request assigned: ',{src}?['TicketNumber']),"
        f"if(equals({src}?['Status'],'Resolved'),concat('Service desk request resolved: ',{src}?['TicketNumber']),"
        f"if(equals({src}?['Status'],'Closed'),if(equals({src}?['AutoClosed'],true),concat('Service desk request auto-closed: ',{src}?['TicketNumber']),concat('Service desk request closed: ',{src}?['TicketNumber'])),"
        f"if(and(equals({src}?['Status'],'In Progress'),greater(coalesce({src}?['ReopenCount'],0),0)),concat('Service desk request reopened: ',{src}?['TicketNumber']),"
        f"if(equals({src}?['Status'],'In Progress'),concat('Service desk work started: ',{src}?['TicketNumber']),"
        f"concat('Service desk update: ',{src}?['TicketNumber'])"
        f"))))))))))"
    )
    return f"@concat({priority_tag},{lifecycle_title})"


def notification_recipient(src):
    on_call = "'oncall@example.com'"
    ooh_p1 = f"and(equals({src}?['Priority'],'P1'),{is_out_of_hours(src)})"
    return (
        f"@if(equals({src}?['Status'],'Pending Approval'),"
        f"if({ooh_p1},concat({src}?['ManagerEmail'],';',{on_call}),{src}?['ManagerEmail']),"
        f"if(and(equals({src}?['Status'],'In Progress'),greater(coalesce({src}?['ReopenCount'],0),0)),"
        f"coalesce({src}?['AssignedTo']?['EMail'],{src}?['Requester']?['EMail']),"
        f"if(equals({src}?['Status'],'Assigned'),"
        f"if(empty({src}?['AssignedTo']?['EMail']),{src}?['Requester']?['EMail'],concat({src}?['Requester']?['EMail'],';',{src}?['AssignedTo']?['EMail'])),"
        f"if(equals({src}?['Status'],'Closed'),"
        f"if(empty({src}?['AssignedTo']?['EMail']),{src}?['Requester']?['EMail'],concat({src}?['Requester']?['EMail'],';',{src}?['AssignedTo']?['EMail'])),"
        f"if({ooh_p1},concat({src}?['Requester']?['EMail'],';',{on_call}),{src}?['Requester']?['EMail'])))))"
    )


def notification_importance(src):
    return f"@if(or(equals({src}?['Priority'],'P1'),equals({src}?['Priority'],'P2')),'High','Normal')"


def html_text(value, fallback):
    return f"replace(replace(replace(coalesce({value},'{fallback}'),'&','&amp;'),'<','&lt;'),'>','&gt;')"


def html_multiline(value, fallback):
    safe = html_text(value, fallback)
    return f"replace(replace({safe},decodeUriComponent('%0D'),''),decodeUriComponent('%0A'),'<br/>')"

if __name__ == "__main__":
    source = "triggerBody()"
    print(json.dumps({
        "subject": notification_subject(source),
        "recipient": notification_recipient(source),
        "importance": notification_importance(source),
    }, indent=2))
