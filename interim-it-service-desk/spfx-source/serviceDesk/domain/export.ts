import { AgentTicket, RequestSummary, PendingApprovalOverview, AuditActionRecord, affectedAudienceLabel } from './tickets';

export function escapeCsvField(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number') return String(value);
  let str = String(value);
  // Neutralize CSV formula injection (OWASP CWE-1236) including leading spaces & DDE triggers
  if (/^[=+\-@\t\r|%]/.test(str) || /^[=+\-@|%]/.test(str.replace(/^[ ]+/, ''))) {
    str = `'${str}`;
  }
  if (/[",\n\r]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

export function exportTicketsToCsv(tickets: (AgentTicket | RequestSummary)[]): string {
  const headers = [
    'Ticket Reference',
    'SharePoint ID',
    'Subject',
    'Status',
    'Priority',
    'Category',
    'Reported Impact',
    'Assessed Impact',
    'Urgency',
    'Who is Affected',
    'Created (UTC)',
    'Assigned To',
    'Resolution Code',
    'Resolution Notes',
    'Resolved At (UTC)',
    'Closed At (UTC)',
    'Auto Closed',
    'Reopen Count',
    'Description',
    'Device Type',
    'Asset Tag',
    'Hardware Error',
    'Software Application',
    'Other Software',
    'Software Version',
    'Software Error',
    'Licence Needed',
    'M365 Service Affected',
    'Other M365 Service',
    'M365 When Started',
    'M365 Error Message',
    'Access System',
    'Access Level',
    'Access Duration',
    'Access End Date',
    'Access Justification',
    'Access System Owner',
    'User Admin Target Account',
    'User Admin Action',
    'User Admin Verification',
    'Network Location',
    'Network Device',
    'Network Users Affected',
    'Network Error',
    'App Request Type',
    'App Mobile Platform',
    'App Version',
    'App Affected Feature',
    'App Error Message',
    'App When Started',
    'App Terminal ID',
    'App Merchant Reference',
    'App Action Requested',
    'App Report Type',
    'App Report Start Date',
    'App Report End Date',
    'App Report Filters',
    'App Report Format',
    'App Business Purpose',
    'Request Type',
    'Change Request Ref',
    'On Behalf Of',
    'Prior Ticket Ref',
    'Source Resource ID'
  ];

  const rows = tickets.map(t => {
    const agentT = t as AgentTicket;
    return [
      t.ticketNumber || '',
      t.id || (t as RequestSummary).officialId || '',
      t.subject || '',
      t.status || '',
      t.priority || '',
      t.categoryCode || '',
      t.reportedImpact || '',
      t.assessedImpact || '',
      t.urgency || '',
      t.affectedAudience ? affectedAudienceLabel(t.affectedAudience) : '',
      t.created || '',
      agentT.assignedToName || '',
      t.resolutionCode || '',
      t.resolutionNotes || '',
      t.resolvedAt || '',
      t.closedAt || '',
      t.autoClosed ? 'Yes' : 'No',
      t.reopenCount !== undefined ? t.reopenCount : 0,
      t.description || '',
      t.deviceType || '',
      t.assetTag || '',
      t.hardwareError || '',
      t.softwareApplication || '',
      t.otherSoftware || '',
      t.softwareVersion || '',
      t.softwareError || '',
      t.licenceNeeded || '',
      t.m365ServiceAffected || '',
      t.otherM365Service || '',
      t.m365WhenStarted || '',
      t.m365ErrorMessage || '',
      t.accessSystem || '',
      t.accessLevel || '',
      t.accessDuration || '',
      t.accessEndDate || '',
      t.accessJustification || '',
      t.accessSystemOwner || '',
      t.userAdminAccount || '',
      t.userAdminAction || '',
      t.userAdminVerification || '',
      t.networkLocation || '',
      t.networkDevice || '',
      t.networkUsersAffected || '',
      t.networkError || '',
      t.appRequestType || '',
      t.appPlatform || '',
      t.appVersion || '',
      t.appFeature || '',
      t.appError || '',
      t.appWhenStarted || '',
      t.appTerminalId || '',
      t.appMerchantReference || '',
      t.appAction || '',
      t.appReportType || '',
      t.appReportStart || '',
      t.appReportEnd || '',
      t.appReportFilters || '',
      t.appReportFormat || '',
      t.appBusinessPurpose || '',
      t.requestType || '',
      t.changeRequestRef || '',
      t.onBehalfOf || '',
      t.priorTicketRef || t.changeRequest?.priorTicketRef || '',
      t.sourceResourceId || t.changeRequest?.sourceResourceId || ''
    ].map(escapeCsvField).join(',');
  });

  return [headers.join(','), ...rows].join('\r\n');
}

export function exportUpdatesToCsv(updates: {
  ticketNumber?: string;
  ticketId: number;
  updateType: string;
  actor: string;
  occurredAt: string;
  messageText: string;
}[]): string {
  const headers = [
    'Ticket Reference',
    'Ticket ID',
    'Update Type',
    'Actor',
    'Occurred At (UTC)',
    'Message Text'
  ];

  const rows = updates.map(u => [
    u.ticketNumber || '',
    u.ticketId,
    u.updateType,
    u.actor,
    u.occurredAt,
    u.messageText
  ].map(escapeCsvField).join(','));

  return [headers.join(','), ...rows].join('\r\n');
}

export function exportApprovalsToCsv(approvals: PendingApprovalOverview[]): string {
  const headers = [
    'Ticket Reference',
    'SharePoint ID',
    'Subject',
    'Category',
    'Status',
    'Approval Stage',
    'Priority',
    'Requester Name',
    'Requester Email',
    'Line Manager Email',
    'Created (UTC)',
    'Aging Hours',
    'Who is Affected',
    'Reported Impact',
    'Urgency',
    'Access System',
    'Access Level',
    'Access Duration',
    'Access Justification',
    'Software Application',
    'Licence Needed',
    'Device Type',
    'Procurement Vendor',
    'Estimated Cost',
    'Stock Availability',
    'CIO Email',
    'Request Type',
    'Change Request Ref',
    'On Behalf Of',
    'Description'
  ];

  const rows = approvals.map(a => {
    let stageDisplay = 'Stage 1: Line Manager Approval';
    if (a.procurementStage === 'PendingCIO') {
      stageDisplay = 'Stage 3: Pending CIO Approval';
    } else if (a.procurementStage === 'ProcurementCollation') {
      stageDisplay = 'Stage 2: IT Procurement Review';
    }

    return [
      a.ticketNumber || '',
      a.id || '',
      a.subject || '',
      a.categoryCode || '',
      a.status || '',
      stageDisplay,
      a.priority || '',
      a.requesterName || '',
      a.requesterEmail || '',
      a.managerEmail || '',
      a.created || '',
      a.ageHours !== undefined ? a.ageHours : '',
      a.affectedAudience ? (affectedAudienceLabel(a.affectedAudience) || a.affectedAudience) : '',
      a.reportedImpact || '',
      a.urgency || '',
      a.accessSystem || '',
      a.accessLevel || '',
      a.accessDuration || '',
      a.accessJustification || '',
      a.softwareApplication || '',
      a.licenceNeeded || '',
      a.deviceType || '',
      a.hardwareProcurement?.vendor || '',
      a.hardwareProcurement?.estimatedCost || '',
      a.hardwareProcurement?.availability || '',
      a.hardwareProcurement?.cioEmail || '',
      a.requestType || '',
      a.changeRequestRef || '',
      a.onBehalfOf || '',
      a.description || ''
    ].map(escapeCsvField).join(',');
  });

  return [headers.join(','), ...rows].join('\r\n');
}

export function exportAuditTrailToCsv(records: AuditActionRecord[]): string {
  const headers = [
    'Command ID',
    'Created (UTC)',
    'Action Type',
    'Ticket ID',
    'Result State',
    'Result Message',
    'Operation ID',
    'Actor Name',
    'Actor Email',
    'Resolution Code',
    'Assessed Impact'
  ];

  const rows = records.map(r => [
    r.id,
    r.created || '',
    r.actionType || '',
    r.ticketId || '',
    r.resultState || '',
    r.resultMessage || '',
    r.operationId || '',
    r.actorName || '',
    r.actorEmail || '',
    r.resolutionCode || '',
    r.newImpact || ''
  ].map(escapeCsvField).join(','));

  return [headers.join(','), ...rows].join('\r\n');
}

export function downloadCsv(filename: string, csvContent: string): void {
  if (typeof document === 'undefined' || typeof window === 'undefined') return;
  const blob = new Blob(['\uFEFF' + csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.setAttribute('href', url);
  link.setAttribute('download', filename);
  link.style.visibility = 'hidden';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
