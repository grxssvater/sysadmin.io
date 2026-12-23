import { DirectoryUser, MaintenanceWindow } from './tickets';

export type ChangeTargetEnvironment = 'Staging' | 'Production' | 'DR';

export type ChangeCategoryOption =
  | 'Application Update'
  | 'Application Deployment/Update'
  | 'Patch / Bug Fix'
  | 'Database Schema'
  | 'Infrastructure / Config'
  | 'API Integration'
  | 'Security Update'
  | 'Card Integration';

export type ChangeType = 'Standard' | 'Normal' | 'Major' | 'Emergency';

export type ChangeSeverityLevel = 'Low' | 'Medium' | 'High' | 'Critical';

export type ChangeExecutionDiscipline =
  | 'CLOUDINFRA'
  | 'DEVOPS'
  | 'DEVSECOPS'
  | 'DBA'
  | 'APP'
  | 'IT';

export type ChangeWorkflowStage =
  | 'ComplianceReview'
  | 'CabScheduled'
  | 'PendingExecutiveApproval'
  | 'Approved'
  | 'InImplementation'
  | 'PIRPending'
  | 'Closed'
  | 'Rejected'
  | 'ChangesRequested';

export interface ChangeCabMeetingRecord {
  requested?: boolean;
  scheduledStartIso?: string;
  scheduledEndIso?: string;
  durationMinutes?: number;
  attendeeEmails?: string[];
  teamsJoinUrl?: string;
  calendarEventId?: string;
  scheduledBy?: string;
  scheduledAt?: string;
  agendaNotes?: string;
}

export interface ChangeApprovalSignOffRow {
  roleTitle: string;
  approverName: string;
  approverEmail: string;
  status: 'Pending' | 'Approved' | 'Rejected';
  verificationMethod?: string;
  operationId?: string;
  decidedAt?: string;
  comments?: string;
}

export interface ChangeComplianceReview {
  status: 'Pending' | 'Verified' | 'Rejected';
  reviewerName?: string;
  reviewerEmail?: string;
  reviewedAt?: string;
  notes?: string;
  checkedAttachments?: boolean;
  checkedRisk?: boolean;
  checkedTesting?: boolean;
  checkedRollback?: boolean;
}

export interface ChangeRequestDetails {
  retrospectiveOnly?: boolean;
  interventionAt?: string;
  interventionReason?: string;
  interventionScope?: string;
  managementNotified?: string;
  catalogueId?: string;
  implementationHistory?: { outcome: string; completedAt: string; actorId: number }[];
  pir?: { reviewer: string; recordedAt: string; summary: string };
  matrixManaged?: boolean;
  roundId?: string;
  pendingRoles?: { role: string; code?: string; email: string }[];
  decisions?: (ChangeApprovalSignOffRow & { roundId: string; code?: string })[];
  referenceHistory?: {previous: string; replacement: string; reason: string; actorId: number; at: string}[];
  primarySubsidiary?: string;
  affectedSubsidiaries?: string[];
  crReferenceId?: string;
  people?: Partial<Record<'requestorNameRole' | 'changeOwnerName' | 'productManagerName' | 'assignedImplementers' | 'rollbackOwner' | 'stakeholders', DirectoryUser[]>>;
  requesterRole?: string;
  applicationRelated?: boolean;
  issuedBy?: string;
  dateRaised?: string;
  requestorNameRole?: string;
  businessUnit?: string;
  applicationOrServiceName?: string;
  targetEnvironment?: ChangeTargetEnvironment;
  suggestedDiscipline?: ChangeExecutionDiscipline;
  targetCloudPlatform?: string;
  changeTitle?: string;
  changeDescription?: string;
  changeCategories?: ChangeCategoryOption[];
  changeType?: ChangeType;
  classificationRationale?: string;
  businessJustification?: string;
  crPriority?: ChangeSeverityLevel;
  scopeOfWork?: string;
  impactLevel?: ChangeSeverityLevel;
  riskLevel?: ChangeSeverityLevel;
  riskAssessmentSummary?: string;
  scheduledDowntime?: 'Yes' | 'No';
  expectedDowntimeDuration?: string;
  businessTechnicalImpact?: string;
  dependencies?: string;
  scheduledDate?: string;
  estimatedDuration?: string;
  plannedStartTime?: string;
  plannedEndTime?: string;
  assignedImplementers?: string;
  executionSteps?: string[];
  preDeploymentTestingSummary?: string;
  postDeploymentSmokeTests?: string[];
  rollbackTriggers?: string;
  estimatedTtr?: string;
  rollbackOwner?: string;
  rollbackSteps?: string[];
  changeOwnerName?: string;
  productManagerName?: string;
  attachedDocuments?: string[];
  complianceReview?: ChangeComplianceReview;
  cabMeeting?: ChangeCabMeetingRecord;
  approvals?: ChangeApprovalSignOffRow[];
  routedTeamCode?: ChangeExecutionDiscipline;
  routedTeamId?: number;
  routedTeamName?: string;
  routedAgentId?: number;
  routedAgentName?: string;
  routedAt?: string;
  routedBy?: string;
  workflowStage?: ChangeWorkflowStage;
  priorTicketRef?: string;
  sourceResourceId?: string;
}

export const CHANGE_GOVERNANCE_LEAD_EMAIL = 'operator@example.com';

export const changeTargetEnvironments: { key: ChangeTargetEnvironment; text: string }[] = [
  { key: 'Staging', text: 'Staging' },
  { key: 'Production', text: 'Production' },
  { key: 'DR', text: 'DR (Disaster Recovery)' }
];

export const changeCategoryOptions: ChangeCategoryOption[] = [
  'Application Deployment/Update',
  'Patch / Bug Fix',
  'Database Schema',
  'Infrastructure / Config',
  'API Integration',
  'Security Update',
  'Card Integration'
];

export const changeTypes: { key: ChangeType; text: string; templateLabel: string; description: string }[] = [
  {
    key: 'Standard',
    text: 'Standard',
    templateLabel: 'Standard',
    description: 'Low-risk, pre-authorized repeatable change following documented steps.'
  },
  {
    key: 'Normal',
    text: 'Normal (Requires full CAB review)',
    templateLabel: 'Normal (Risk-based authorization)',
    description: 'Planned production or business change requiring Compliance review and CAB sign-off.'
  },
  {
    key: 'Major',
    text: 'Major (Requires full CAB review)',
    templateLabel: 'Major (Requires full CAB review)',
    description: 'High-impact architectural or cross-entity change requiring full executive CAB approval.'
  },
  {
    key: 'Emergency',
    text: 'Emergency (Requires Emergency CAB approval)',
    templateLabel: 'Emergency (Expedited authorization)',
    description: 'Expedited authorization and retrospective review.'
  }
];

export const changeSeverityLevels: ChangeSeverityLevel[] = ['Low', 'Medium', 'High', 'Critical'];

export const changeExecutionQueues: {
  code: ChangeExecutionDiscipline;
  label: string;
  defaultLead: string;
  leadEmail: string;
  description: string;
}[] = [
  {
    code: 'CLOUDINFRA',
    label: 'Cloud Infrastructure',
    defaultLead: 'Abayomi Onawole',
    leadEmail: 'operator@example.com',
    description: 'Compute VMs (MTN Cloud, Huawei Cloud, FusionCube DP2200 HCI, GCP, AWS), storage, and virtual networks.'
  },
  {
    code: 'DEVOPS',
    label: 'DevOps & Platform Engineering',
    defaultLead: 'Adeola Daniel-Oriazowan',
    leadEmail: 'operator@example.com',
    description: 'CI/CD deployments, Kubernetes/CCE clusters, application releases, and infrastructure-as-code changes.'
  },
  {
    code: 'DEVSECOPS',
    label: 'DevSecOps & Information Security',
    defaultLead: 'Victor Osehodion',
    leadEmail: 'operator@example.com',
    description: 'Firewalls, WAF rules, SSL/TLS, security patches, IAM hardening, and vulnerability remediation.'
  },
  {
    code: 'DBA',
    label: 'Database Administration (DBA)',
    defaultLead: 'Ayodeji Oladejo',
    leadEmail: 'operator@example.com',
    description: 'Database schema migrations, RDS/Cloud SQL/AlloyDB changes, backups, and SQL execution.'
  },
  {
    code: 'APP',
    label: 'Product / Application Support',
    defaultLead: 'Uduak Bassey',
    leadEmail: 'operator@example.com',
    description: 'Application-level configurations, ExampleOrg/ExampleOrgPay product changes, and banking platform releases.'
  },
  {
    code: 'IT',
    label: 'IT Support',
    defaultLead: 'Oluwafemi Ojo',
    leadEmail: 'operator@example.com',
    description: 'Workplace systems, endpoints, M365 tenant configuration, and branch network hardware.'
  }
];

export const changePlatformOptions = [
  'MTN Cloud',
  'Huawei Cloud',
  'On-Premises (Huawei FusionCube DP2200 HCI)',
  'Google Cloud Platform (GCP)',
  'Amazon Web Services (AWS)',
  'ExampleOrg / Core Banking Platform',
  'ExampleOrgPay / Payment Gateway',
  'Microsoft 365 / Entra ID',
  'Other / Multi-Platform'
];

export interface CabStakeholderPreset {
  key: string;
  roleTitle: string;
  name: string;
  email: string;
  scope: 'CoreCAB' | 'Executive' | 'Subsidiary' | 'Security';
}

// Per ExampleOrg Change Governance rules and 27 Nov Compliance call,
// Internal Audit must never be listed as an operational approver.
export const CAB_STAKEHOLDER_PRESETS: CabStakeholderPreset[] = [
  {
    key: 'GCIO',
    roleTitle: 'GCIO',
    name: 'Segun Sanusi',
    email: 'operator@example.com',
    scope: 'CoreCAB'
  },
  {
    key: 'CISO',
    roleTitle: 'CISO',
    name: 'Lanre Banjo',
    email: 'operator@example.com',
    scope: 'Security'
  },
  {
    key: 'GCTO',
    roleTitle: 'GCTO',
    name: 'Daniel Ale',
    email: 'operator@example.com',
    scope: 'Executive'
  },
  {
    key: 'GCOO',
    roleTitle: 'GCOO',
    name: 'Abubakar Soyemi',
    email: 'operator@example.com',
    scope: 'Executive'
  },
  {
    key: 'BRIC',
    roleTitle: 'Group Head, BRIC',
    name: 'Blaise Oluwole',
    email: 'operator@example.com',
    scope: 'CoreCAB'
  }
];

export const CHANGE_OFFICE = 'IT Compliance/Change Management Office';

export function concurrenceLabel(details: ChangeRequestDetails, role: string): string {
  const collecting = details.pendingRoles?.some(entry => entry.role === role);
  const decision = (details.decisions || []).filter(row => row.roleTitle === role && (!collecting || row.roundId === details.roundId)).pop();
  return decision?.status || 'Pending';
}

export function implementationRecord(details: ChangeRequestDetails): string {
  const entries = (details.implementationHistory || []).map(row => row.completedAt + ' - ' + row.outcome);
  if (details.retrospectiveOnly) entries.push('Emergency intervention (retrospective only)',
    'Performed at ' + (details.interventionAt || '-') + ' WAT',
    'Prior authorization unavailable: ' + (details.interventionReason || '-'),
    'Containment or restoration: ' + (details.interventionScope || '-'),
    'Notification record: ' + (details.managementNotified || '-'));
  if (details.pir) entries.push('Review by ' + details.pir.reviewer + ' on ' + details.pir.recordedAt + ': ' + details.pir.summary);
  return entries.join('\n');
}

export function subsidiaryLine(details: ChangeRequestDetails): string {
  const others = (details.affectedSubsidiaries || []).filter(code => code !== details.primarySubsidiary);
  return [details.primarySubsidiary || 'Pending Governance confirmation', ...others].join(', ');
}

export function recordCategories(details: ChangeRequestDetails): ChangeCategoryOption[] {
  return details.changeCategories?.some(c => c === 'Application Update')
    ? ['Application Update', ...changeCategoryOptions.filter(c => c !== 'Application Deployment/Update')]
    : changeCategoryOptions;
}

export function isApplicationChange(details: ChangeRequestDetails): boolean {
  return !!details.applicationRelated || !!details.changeCategories?.some(c =>
    c === 'Application Deployment/Update' || c === 'Application Update');
}

export function requiresProductManagerSignoff(details: Pick<ChangeRequestDetails, 'changeCategories' | 'suggestedDiscipline'>): boolean {
  const cats = details.changeCategories || [];
  if (cats.some(c => c === 'Application Deployment/Update' || c === 'Application Update' || c === 'Patch / Bug Fix' || c === 'API Integration' || c === 'Card Integration')) {
    return true;
  }
  if (details.suggestedDiscipline === 'APP') return true;
  return false;
}

export function requiredNoticeHours(changeType?: ChangeType, risk?: ChangeSeverityLevel): number {
  if (changeType === 'Standard' || changeType === 'Emergency') return 0;
  if (risk === 'High') return 72;
  if (changeType !== 'Normal') return 0;
  return risk === 'Medium' ? 48 : risk === 'Low' ? 24 : 0;
}

export interface ChangeScheduleAdvisory {
  leadTimeHours: number;
  requiredHours: number;
  isShortNotice: boolean;
  activeFreezeWindows: MaintenanceWindow[];
  warnings: string[];
}

export function evaluateChangeSchedule(
  details: Pick<ChangeRequestDetails, 'changeType' | 'riskLevel' | 'scheduledDate' | 'plannedStartTime'>,
  calendarEvents: MaintenanceWindow[] = [],
  nowMs = Date.now()
): ChangeScheduleAdvisory {
  const reqHours = requiredNoticeHours(details.changeType, details.riskLevel);
  const warnings: string[] = [];
  let leadTimeHours = 0;
  let isShortNotice = false;
  const activeFreezeWindows: MaintenanceWindow[] = [];

  if (details.scheduledDate) {
    const startClock = (details.plannedStartTime || '00:00').replace(/[^0-9:]/g, '').slice(0, 5) || '00:00';
    const scheduledMs = Date.parse(`${details.scheduledDate}T${startClock}:00+01:00`);
    if (Number.isFinite(scheduledMs)) {
      leadTimeHours = Math.round(((scheduledMs - nowMs) / 3600000) * 10) / 10;
      if (reqHours > 0 && leadTimeHours < reqHours) {
        isShortNotice = true;
        warnings.push(
          `Allow at least ${reqHours} calendar hours after Governance confirms completeness. Only ${Math.max(0, leadTimeHours)} hours remain before the planned start.`
        );
      }

      const dayStart = Date.parse(`${details.scheduledDate}T00:00:00+01:00`);
      const dayEnd = Date.parse(`${details.scheduledDate}T23:59:59+01:00`);
      for (const evt of calendarEvents) {
        if (evt.category !== 'Freeze' || evt.status === 'Completed') continue;
        const evtStart = Date.parse(evt.startDateTime);
        const evtEnd = Date.parse(evt.endDateTime);
        if (Number.isFinite(evtStart) && Number.isFinite(evtEnd) && evtEnd >= dayStart && evtStart <= dayEnd) {
          activeFreezeWindows.push(evt);
        }
      }
      if (activeFreezeWindows.length > 0 && details.changeType !== 'Emergency') {
        warnings.push(
          `Scheduled date overlaps an active Change Freeze window (${activeFreezeWindows.map(w => w.title).join(', ')}). Non-emergency changes during a freeze period require an Emergency classification or rescheduled window.`
        );
      }
    }
  }

  if (details.changeType === 'Emergency') {
    warnings.push(
      'Request expedited authorization from E-CAB or the designated emergency authority. Record urgent interventions for retrospective review. A meeting is optional.'
    );
  }

  return {
    leadTimeHours,
    requiredHours: reqHours,
    isShortNotice,
    activeFreezeWindows,
    warnings
  };
}

export function serializeChangeRequestPayload(details: ChangeRequestDetails): string {
  return JSON.stringify(details);
}

export function parseChangeRequestPayload(raw?: string): ChangeRequestDetails | undefined {
  if (!raw || !raw.trim()) return undefined;
  try {
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object') {
      return parsed as ChangeRequestDetails;
    }
  } catch {
    // Ignore non-JSON payloads cleanly
  }
  return undefined;
}

export function summarizeChangeRequestToDescription(details: ChangeRequestDetails): string {
  const lines: string[] = [
    `Change Title: ${(details.changeTitle || '').trim() || 'Untitled Change'}`,
    `Change Type: ${details.changeType || 'Normal'} | Priority: ${details.crPriority || 'Medium'} | Impact: ${details.impactLevel || 'Medium'} | Risk: ${details.riskLevel || 'Medium'}`,
    `Target Environment: ${details.targetEnvironment || 'Production'} | Application / Service: ${(details.applicationOrServiceName || '').trim() || '-'}`,
    `Suggested Execution Queue: ${details.suggestedDiscipline || 'CLOUDINFRA'}`,
    `Scheduled Window: ${details.scheduledDate || 'TBD'} (${details.plannedStartTime || 'TBD'} to ${details.plannedEndTime || 'TBD'}, Duration: ${details.estimatedDuration || 'TBD'})`,
    `Business Unit: ${(details.businessUnit || '').trim() || '-'} | Change Owner: ${(details.changeOwnerName || '').trim() || '-'}`,
    '',
    'Change Description:',
    (details.changeDescription || '').trim(),
    '',
    'Business Justification:',
    (details.businessJustification || '').trim()
  ];
  return lines.join('\n').slice(0, 3900);
}

export function normalizeLineItems(lines?: string[]): string[] {
  return (lines || []).map(l => l.trim()).filter(Boolean);
}

export function validateChangeRequestDetails(details: ChangeRequestDetails): Record<string, string> {
  const errors: Record<string, string> = {};
  if (details.retrospectiveOnly) {
    if (details.changeType !== 'Emergency') errors.changeType = 'Only emergency changes support retrospective intervention.';
    const when = Date.parse((details.interventionAt || '') + '+01:00');
    if (!Number.isFinite(when) || when > Date.now()) errors.interventionAt = 'Enter the actual intervention date and time in WAT.';
    if (!details.interventionReason?.trim()) errors.interventionReason = 'Explain the emergency and attempts to reach the designated authority.';
    if (!details.interventionScope?.trim()) errors.interventionScope = 'Record the minimum intervention and its outcome.';
    if (!details.managementNotified?.trim()) errors.managementNotified = 'Record how and when management and the designated authority were notified.';
  }
  if (details.people) {
    const required: (keyof NonNullable<ChangeRequestDetails['people']>)[] = ['requestorNameRole','changeOwnerName','rollbackOwner','assignedImplementers'];
    if (requiresProductManagerSignoff(details)) required.push('productManagerName');
    for (const key of required) {
      const users = details.people[key] || [];
      if (!users.length || users.some(person => !person.key || !person.email || !person.name)) errors[key] = 'Select a directory identity with email.';
    }
  }
  if (!details.requestorNameRole?.trim()) errors.requestorNameRole = 'Enter requestor name and role.';
  if (!details.businessUnit?.trim()) errors.businessUnit = 'Enter your business unit or department.';
  if (!details.applicationOrServiceName?.trim()) errors.applicationOrServiceName = 'Enter the target application or infrastructure service.';
  if (!details.targetEnvironment) errors.targetEnvironment = 'Select the target environment.';
  if (!details.suggestedDiscipline) errors.suggestedDiscipline = 'Select the primary execution discipline / target queue.';
  if (!details.changeTitle?.trim()) errors.changeTitle = 'Enter a brief change title.';
  if (!details.changeDescription?.trim()) errors.changeDescription = 'Provide a clear description of the change.';
  if (!details.changeCategories || details.changeCategories.length === 0) errors.changeCategories = 'Select at least one change category.';
  if (details.changeType === 'Standard' && !details.catalogueId?.trim()) errors.catalogueId = 'Enter the approved catalogue ID.';
  if (!details.changeType) errors.changeType = 'Select the type of change (Standard, Normal or Emergency).';
  if (!details.classificationRationale?.trim()) errors.classificationRationale = 'Record the rationale for the selected change type.';
  if (!details.businessJustification?.trim()) errors.businessJustification = 'Explain the business justification and impact of not implementing.';
  if (!details.crPriority) errors.crPriority = 'Select the change priority.';
  if (!details.scopeOfWork?.trim()) errors.scopeOfWork = 'Provide the technical scope of work.';
  if (!details.impactLevel) errors.impactLevel = 'Select the impact level.';
  if (!details.riskLevel) errors.riskLevel = 'Select the risk level.';
  if (!details.scheduledDowntime) errors.scheduledDowntime = 'Indicate whether downtime is required.';
  if (details.scheduledDowntime === 'Yes' && !details.expectedDowntimeDuration?.trim()) {
    errors.expectedDowntimeDuration = 'Specify expected downtime duration.';
  }
  if (!details.businessTechnicalImpact?.trim()) errors.businessTechnicalImpact = 'Describe expected user, technical, or operational impact.';
  if (!details.dependencies?.trim()) errors.dependencies = 'List dependencies, upstream/downstream systems, or state None.';
  if (!details.scheduledDate?.trim()) errors.scheduledDate = 'Select the scheduled deployment date.';
  if (!details.estimatedDuration?.trim()) errors.estimatedDuration = 'Specify the estimated implementation duration.';
  if (!details.plannedStartTime?.trim()) errors.plannedStartTime = 'Enter planned start time.';
  if (!details.plannedEndTime?.trim()) errors.plannedEndTime = 'Enter planned end time.';
  if (!details.assignedImplementers?.trim()) errors.assignedImplementers = 'Specify assigned implementers / team role.';
  if (normalizeLineItems(details.executionSteps).length === 0) errors.executionSteps = 'Enter at least one step-by-step execution step.';
  if (!details.preDeploymentTestingSummary?.trim()) errors.preDeploymentTestingSummary = 'Summarize pre-deployment testing or checks.';
  if (normalizeLineItems(details.postDeploymentSmokeTests).length === 0) errors.postDeploymentSmokeTests = 'Enter at least one post-deployment smoke test verification.';
  if (!details.rollbackTriggers?.trim()) errors.rollbackTriggers = 'Specify rollback trigger thresholds.';
  if (!details.estimatedTtr?.trim()) errors.estimatedTtr = 'Specify estimated time to rollback (TTR).';
  if (!details.rollbackOwner?.trim()) errors.rollbackOwner = 'Specify the rollback owner / implementer.';
  if (normalizeLineItems(details.rollbackSteps).length === 0) errors.rollbackSteps = 'Enter at least one rollback step.';
  if (!details.changeOwnerName?.trim()) errors.changeOwnerName = 'Enter the Change Owner name.';
  if (requiresProductManagerSignoff(details) && !details.productManagerName?.trim()) {
    errors.productManagerName = 'Enter the Product Manager name for application/product changes.';
  }
  if (details.priorTicketRef && details.priorTicketRef.trim()) {
    const ref = details.priorTicketRef.trim();
    if (ref.length > 64 || !/^ITSR-\d{4}-\d{6,}$/i.test(ref)) {
      errors.priorTicketRef = 'Enter a valid prior ticket reference (e.g. ITSR-2026-000012).';
    }
  }
  if (details.sourceResourceId && details.sourceResourceId.trim().length > 160) {
    errors.sourceResourceId = 'Source resource ID cannot exceed 160 characters.';
  }
  return errors;
}

export function changeDisciplineToSeverityPriority(level?: ChangeSeverityLevel): 'High' | 'Medium' | 'Low' {
  if (level === 'Critical' || level === 'High') return 'High';
  if (level === 'Medium') return 'Medium';
  return 'Low';
}

export function retrospectiveOutcome(ticket?: {
  categoryCode?: string; status: string; changeRequestPayload?: string; resolutionNotes?: string;
}): string | undefined {
  if (ticket?.categoryCode !== 'CHANGEREQUEST' || (ticket.status !== 'Resolved' && ticket.status !== 'Closed')) return undefined;
  const change = parseChangeRequestPayload(ticket.changeRequestPayload);
  if (change?.retrospectiveOnly !== true || change.changeType !== 'Emergency') return undefined;
  const action = typeof change.interventionScope === 'string' ? change.interventionScope.trim() : '';
  return ticket.resolutionNotes?.trim() || action || 'Emergency intervention recorded. Contact the Change Management Office for the outcome.';
}
