"""Retry only a mail send the connector explicitly rejected for throttling."""
from closure_window import after, condition


def send_with_backoff(name, actions, sent_name, unknown_name):
    send = actions[name]
    mark_sent = actions[sent_name]
    mark_unknown = actions[unknown_name]
    retry = f'{name}_retry'
    wait = f'{name}_backoff'
    headers = f"outputs('{name}')?['headers']"
    retry_after = f"string(coalesce({headers}?['Retry-After'],{headers}?['retry-after'],''))"
    seconds = f"if(isInt({retry_after}),int({retry_after}),60)"
    return {
        name: send,
        sent_name: mark_sent,
        f'{name}_handle_failure': {
            **condition(f"@and(equals(outputs('{name}')?['statusCode'],429),lessOrEquals({seconds},300))", {
                wait: {'type': 'Wait', 'inputs': {'interval': {'count': f'@max(60,{seconds})', 'unit': 'Second'}}, 'runAfter': {}},
                retry: {**send, 'runAfter': after(wait)},
                f'{retry}_sent': {**mark_sent, 'runAfter': after(retry)},
                f'{retry}_unknown': {**mark_unknown, 'runAfter': {retry: ['Failed', 'TimedOut']}},
            }, otherwise={unknown_name: {**mark_unknown, 'runAfter': {}}}),
            'runAfter': {name: ['Failed', 'TimedOut']},
        },
    }
