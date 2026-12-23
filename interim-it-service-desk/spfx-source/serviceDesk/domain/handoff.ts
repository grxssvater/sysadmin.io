import { AgentTicket, MessageEntry, ParsedDbaHandoff, ParsedProductHandoff, parseDbaHandoffFromMessages, parseProductHandoffFromMessages } from './tickets';

/** Notes provide context; only the protected ticket supplies current handoff state. */
export function productHandoffSnapshot(ticket: AgentTicket, messages: MessageEntry[]): ParsedProductHandoff {
  const parsed = parseProductHandoffFromMessages(messages);
  const state = ticket.productHandoffState || 'None';
  const sameState = parsed.state === state;
  const sameAssignee = Boolean(ticket.productAssigneeEmail && parsed.assigneeEmail?.toLowerCase() === ticket.productAssigneeEmail.toLowerCase());
  return {
    state,
    assigneeEmail: ticket.productAssigneeEmail,
    assigneeName: ticket.productAssignee || (sameAssignee ? parsed.assigneeName : undefined),
    handoffNotes: ticket.productHandoffNotes || (sameState && sameAssignee ? parsed.handoffNotes : undefined),
    findings: ticket.productFindings || (sameState ? parsed.findings : undefined),
    releaseDisposition: ticket.productReleaseDisposition,
    timestamp: sameState ? parsed.timestamp : undefined
  };
}

export function dbaHandoffSnapshot(ticket: AgentTicket, messages: MessageEntry[]): ParsedDbaHandoff {
  const parsed = parseDbaHandoffFromMessages(messages);
  const state = ticket.dbaHandoffState || 'None';
  return parsed.state === state ? { ...parsed, state } : { state };
}
