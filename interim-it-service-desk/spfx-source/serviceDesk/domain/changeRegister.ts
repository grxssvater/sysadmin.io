import { AgentTicket } from './tickets';
import { approvalDeadline, readReview } from './rfcReview';

export function emergencyDeadlines(instant: string, days = [1,2,5], holidays: string[] = []): string[] {
  return days.map(target => {
    const date = new Date(Date.parse(instant) + 3600000);
    if (!Number.isFinite(date.getTime()) || !Number.isInteger(target) || target < 1 || target > 60) return '';
    let count = 0;
    for (let index = 0; index < 366 && count < target; index++) {
      date.setUTCDate(date.getUTCDate() + 1);
      if (date.getUTCDay() !== 0 && date.getUTCDay() !== 6 && holidays.indexOf(date.toISOString().slice(0,10)) < 0) count++;
    }
    return count === target ? date.toISOString().slice(0,10) : '';
  });
}

export function registerRow(ticket: AgentTicket): Record<string, string> {
  const details = ticket.changeRequest || {};
  const review = readReview(ticket.rfcReview);
  const performed = details.retrospectiveOnly && details.interventionAt ? details.interventionAt + '+01:00' :
    details.implementationHistory?.slice(-1)[0]?.completedAt;
  const deadlines = performed && (review?.classification || details.changeType) === 'Emergency' ?
    emergencyDeadlines(performed, review?.emergencyDays, review?.holidays) : [];
  const pending = (details.pendingRoles || []).filter(role => !(details.decisions || []).some(row =>
    row.roundId === details.roundId && row.code === role.code && row.roleTitle === role.role && row.approverEmail === role.email));
  return {
    Reference: ticket.changeRequestRef || details.crReferenceId || 'Pending',
    Ticket: ticket.ticketNumber, Primary: details.primarySubsidiary || 'Unconfirmed',
    Superseded: (details.referenceHistory || []).map(entry => entry.previous).join(', '),
    Affected: (details.affectedSubsidiaries || []).join(', '),
    Change: details.changeTitle || ticket.subject, Application: details.applicationOrServiceName || '',
    Type: review?.classification || details.changeType || '', Risk: review?.risk || details.riskLevel || '',
    DocumentationDue: deadlines[0] || '', RetrospectiveDue: deadlines[1] || '', ReviewDue: deadlines[2] || '',
    Target: review ? approvalDeadline(review) || '' : '',
    Stage: ticket.changeWorkflowStage || '', Status: ticket.status,
    Outstanding: pending.map(role => [role.code, role.role, role.email].filter(Boolean).join(' ')).join(', '),
    Year: ticket.created.slice(0, 4), Created: ticket.created, Category: (details.changeCategories || []).join(', '),
    Department: details.businessUnit || '', Owner: details.changeOwnerName || '', Product: details.productManagerName || '',
    Implementers: details.assignedImplementers || '', Assigned: ticket.assignedToName || '',
    Planned: details.scheduledDate || '', Resolved: ticket.resolvedAt || '',
    Outcome: details.retrospectiveOnly ? 'Emergency intervention' : details.implementationHistory?.slice(-1)[0]?.outcome || ticket.resolutionCode || '',
    Reviewed: details.pir?.recordedAt || '', Reviewer: details.pir?.reviewer || ''
  };
}

export function registerCsv(rows: Record<string, string>[]): string {
  if (!rows.length) return '';
  const keys = Object.keys(rows[0]);
  const escape = (value: string): string => {
    const safe = /^[\s]*[=+@-]/.test(value) ? "'" + value : value;
    return '"' + safe.replace(/"/g, '""') + '"';
  };
  return [keys.join(','), ...rows.map(row => keys.map(key => escape(row[key] || '')).join(','))].join('\r\n');
}
