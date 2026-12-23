import { AttachmentPolicy, StagedAttachment, TicketAttachment } from './attachments';
import { DataHandlingDetails, validateDataHandlingDetails } from './dataHandling';
export * from './dataHandling';
import { RfcEvidenceEntry } from './rfcEvidence';
import {
  ApplicationSupportDetails,
  validateApplicationDetails,
  findSubcategory,
  getApplicationApprovalRole
} from './applicationSupport';
export * from './applicationSupport';
import { HROnboardingDetails, validateHROnboardingDetails } from './hrOnboarding';
export * from './hrOnboarding';
import { CloudProvisioningDetails, validateCloudProvisioningDetails } from './cloudProvisioning';
export * from './cloudProvisioning';
import { ChangeRequestDetails, validateChangeRequestDetails } from './changeRequest';
export * from './changeRequest';
export const resolutionCodes = [
  { key: 'Fixed', text: 'Fixed' },
  { key: 'Workaround', text: 'Workaround provided' },
  { key: 'Fulfilled', text: 'Request fulfilled' }
];
export interface ResolutionDetails { resolutionCode?: string; resolutionNotes?: string; resolvedAt?: string; closedAt?: string; autoClosed?: boolean; reopenCount?: number; }
export type Impact = 'High' | 'Medium' | 'Low';
export const affectedAudiences = [
  { key: 'Self', text: 'Just me', impact: 'Low' },
  { key: 'Team', text: 'My team or department', impact: 'Medium' },
  { key: 'Organisation', text: 'Whole organisation', impact: 'High' },
  { key: 'Customers', text: 'Customers', impact: 'High' },
  { key: 'Partners', text: 'External stakeholders or partners', impact: 'High' }
] as const;
export type AffectedAudience = typeof affectedAudiences[number]['key'];
export function affectedAudienceLabel(key?: AffectedAudience): string | undefined {
  return affectedAudiences.find(option => option.key === key)?.text;
}
export interface Category { code: string; title: string; requiresApproval?: boolean; }
export const hardwareDevices = ['Laptop', 'Desktop', 'Monitor', 'Keyboard', 'Mouse', 'Headset', 'Docking Station', 'Printer', 'Other'];
export const hardwareRequestTypes = [
  { key: 'Procurement', text: 'New Asset / Peripheral Request (Requires Line Manager Approval)' },
  { key: 'Repair', text: 'Hardware Repair / Troubleshooting (Existing Equipment)' }
] as const;
export type HardwareRequestType = typeof hardwareRequestTypes[number]['key'];
export interface HardwareProcurementDetails {
  vendor?: string;
  estimatedCost?: string;
  availability?: string;
  procurementNotes?: string;
  cioEmail?: string;
  stage?: 'LineManager' | 'ProcurementCollation' | 'PendingCIO' | 'Approved' | 'Rejected';
}
export interface HardwareDetails {
  deviceType?: string;
  assetTag?: string;
  hardwareError?: string;
  hardwareRequestType?: HardwareRequestType;
  hardwareProcurement?: HardwareProcurementDetails;
}
export const softwareApplications = [
  'Adobe Acrobat / Reader',
  'Addigy',
  'Sophos VPN',
  'CrowdStrike Falcon',
  'Microsoft 365 Desktop Apps',
  'Other'
];
export interface SoftwareDetails {
  softwareApplication?: string;
  otherSoftware?: string;
  softwareVersion?: string;
  softwareError?: string;
  licenceNeeded?: 'Yes' | 'No';
}
export const m365Services = [
  'Outlook / Exchange',
  'Microsoft Teams',
  'OneDrive for Business',
  'SharePoint Online',
  'Office Suite',
  'Other'
];
export interface M365Details {
  m365ServiceAffected?: string;
  otherM365Service?: string;
  m365WhenStarted?: string;
  m365ErrorMessage?: string;
}
export const accessLevels = ['Read', 'Read/Write', 'Administrator'];
export const accessDurations = ['Permanent', 'Temporary'];
export interface AccessDetails {
  accessSystem?: string;
  accessLevel?: string;
  accessDuration?: 'Permanent' | 'Temporary';
  accessEndDate?: string;
  accessJustification?: string;
  accessSystemOwner?: string;
}
export const userAdminActions = [
  'Password Reset',
  'Account Unlock',
  'MFA Reset',
  'Other'
];
export interface UserAdminDetails {
  userAdminAccount?: string;
  userAdminAction?: string;
  userAdminVerification?: string;
}
export const networkDevices = [
  'Wi-Fi',
  'LAN / Ethernet',
  'VPN',
  'Internet Outage',
  'Router / Switch',
  'Other'
];
export const networkUsersAffected = [
  'Single User',
  'Multiple Users (2-10)',
  'Department / Floor',
  'Entire Site / Branch'
];
export interface NetworkDetails {
  networkLocation?: string;
  networkDevice?: string;
  networkError?: string;
  networkUsersAffected?: string;
}
export type RequestType = 'Incident' | 'Service Request';
export interface TicketDraft extends HardwareDetails, SoftwareDetails, M365Details, AccessDetails, UserAdminDetails, NetworkDetails, ApplicationSupportDetails, HROnboardingDetails, CloudProvisioningDetails {
  subject: string;
  description: string;
  categoryCode: string;
  affectedAudience?: AffectedAudience;
  reportedImpact: Impact;
  urgency: Impact;
  managerEmail?: string;
  onBehalfOf?: string;
  requestType?: RequestType;
  changeRequestRef?: string;
  changeRequest?: ChangeRequestDetails;
  changeRequestPayload?: string;
  changeWorkflowStage?: string;
  rfcReview?: string;
  dataHandling?: DataHandlingDetails;
  priorTicketRef?: string;
  sourceResourceId?: string;
}
export interface Receipt { id: number; created: string; operationId: string; ticketNumber: string; }
export type ProductHandoffState = 'None' | 'WithProduct' | 'Returned';
export type ProductReleaseDisposition = 'Hotfix' | 'ScheduledRelease';
export type DbaHandoffState = 'None' | 'WithDba' | 'Completed';

export interface ControlledAuditSummary {
  generatedAtUtc: string;
  exportedBy: string;
  siteUrl: string;
  requestCount: number;
  approvalCount: number;
  actionCount: number;
  publicUpdateCount: number;
  internalNoteCount: number;
  attachmentCount: number;
  archiveBytes: number;
}

export interface RequestSummary extends Receipt, ResolutionDetails, HardwareDetails, SoftwareDetails, M365Details, AccessDetails, UserAdminDetails, NetworkDetails, ApplicationSupportDetails, HROnboardingDetails, CloudProvisioningDetails {
  subject: string;
  status: string;
  categoryCode: string;
  description: string;
  affectedAudience?: AffectedAudience;
  reportedImpact: Impact;
  urgency: Impact;
  priority?: string;
  assessedImpact?: Impact;
  officialId?: number;
  version?: string;
  onBehalfOf?: string;
  requestType?: RequestType;
  changeRequestRef?: string;
  changeRequest?: ChangeRequestDetails;
  changeRequestPayload?: string;
  changeWorkflowStage?: string;
  rfcReview?: string;
  dataHandling?: DataHandlingDetails;
  cabMeetingUrl?: string;
  cabMeetingScheduledAt?: string;
  assignedToId?: number;
  assignedToName?: string;
  managerEmail?: string;
  productHandoffState?: ProductHandoffState;
  productAssignee?: string;
  productAssigneeEmail?: string;
  escalatedTeamId?: number;
  productHandoffNotes?: string;
  productFindings?: string;
  slaPausedAt?: string;
  slaPausedTotalSeconds?: number;
  productReleaseDisposition?: ProductReleaseDisposition;
  dbaHandoffState?: DbaHandoffState;
  priorTicketRef?: string;
  sourceResourceId?: string;
}
export function queueTicketFromSearch(search: string): number | undefined {
  const params = new URLSearchParams(search);
  const raw = params.get('ticket');
  if (params.get('view') !== 'queue' || !raw || !/^[1-9][0-9]{0,9}$/.test(raw)) return undefined;
  const id = Number(raw);
  return id <= 2147483647 ? id : undefined;
}
export function ticketNumber(id: number, created: string): string {
  const year = new Date(created).getUTCFullYear();
  if (!Number.isInteger(id) || id < 1 || !Number.isFinite(year)) throw new Error('Invalid receipt.');
  return `ITSR-${year}-${(id < 1000000 ? ('000000' + id).slice(-6) : String(id))}`;
}
export function requiresManagerApproval(draft: Pick<TicketDraft, 'categoryCode' | 'licenceNeeded' | 'appRequestType' | 'appFeature' | 'hardwareRequestType' | 'onboardingType'>, category?: Category): boolean {
  if (draft.categoryCode === 'APPSUPPORT') {
    if (draft.appRequestType === 'REPORT') return false;
    const sub = findSubcategory(draft.appRequestType, draft.appFeature);
    if (sub?.requiresApproval) return true;
    return Boolean(category?.requiresApproval);
  }
  if (draft.categoryCode === 'HARDWARE' && draft.hardwareRequestType === 'Procurement') return true;
  if (draft.categoryCode === 'HRONBOARDING') {
    const d = draft as TicketDraft;
    if (d.onboardingMode === 'Cohort') {
      const members = d.cohortMembers || [];
      return members.some(m => {
        const type = m.onboardingType || 'Both';
        return (type === 'Both' || type === 'WorkTools') && m.deviceType !== 'None' && m.deviceType !== 'None (BYOD / Not Required)';
      });
    }
    return draft.onboardingType === 'Both' || draft.onboardingType === 'WorkTools';
  }
  if (draft.categoryCode === 'CLOUDPROVISIONING' || draft.categoryCode === 'CLOUDINFRA' || draft.categoryCode === 'DBA' || draft.categoryCode === 'DEVOPS' || draft.categoryCode === 'DEVSECOPS' || draft.categoryCode === 'CHANGEREQUEST' || draft.categoryCode === 'DATAHANDLING') return false;
  return Boolean(category?.requiresApproval || (draft.categoryCode === 'SOFTWARE' && draft.licenceNeeded === 'Yes'));
}
export function validateDraft(draft: TicketDraft, category?: Category, currentUserEmail?: string): Record<string, string> {
  const errors: Record<string, string> = {};
  const isCloud = draft.categoryCode === 'CLOUDPROVISIONING' || draft.categoryCode === 'CLOUDINFRA' || draft.categoryCode === 'DBA' || draft.categoryCode === 'DEVOPS' || draft.categoryCode === 'DEVSECOPS';
  const isChange = draft.categoryCode === 'CHANGEREQUEST';
  const isDataHandling = draft.categoryCode === 'DATAHANDLING';
  const isHR = draft.categoryCode === 'HRONBOARDING';
  const isAccess = draft.categoryCode === 'ACCESS';
  const isRequisition = isCloud || isChange || isHR || isAccess || isDataHandling;

  if (!isRequisition) {
    if (!draft.subject?.trim() || draft.subject.trim().length > 160) errors.subject = 'Enter a subject of 1–160 characters.';
    if (!draft.description?.trim() || draft.description.trim().length > 4000) errors.description = 'Describe the issue using 1–4,000 characters.';
  } else {
    if (draft.subject && draft.subject.trim().length > 160) errors.subject = 'Enter a subject of 1–160 characters.';
    if (draft.description && draft.description.trim().length > 4000) errors.description = 'Describe the issue using 1–4,000 characters.';
  }

  if (!draft.categoryCode) errors.categoryCode = 'Choose a category.';

  if (!isRequisition) {
    if (draft.affectedAudience !== undefined && !affectedAudiences.some(option => option.key === draft.affectedAudience && option.impact === draft.reportedImpact)) {
      errors.affectedAudience = 'Choose who is affected.';
    }
    if (['High', 'Medium', 'Low'].indexOf(draft.reportedImpact) < 0) errors.reportedImpact = 'Choose the impact.';
    if (['High', 'Medium', 'Low'].indexOf(draft.urgency) < 0) errors.urgency = 'Choose the urgency.';
  }
  if (draft.categoryCode === 'HARDWARE') {
    if (hardwareDevices.indexOf(draft.deviceType || '') < 0) errors.deviceType = 'Choose the affected device.';
    if (draft.hardwareRequestType && !hardwareRequestTypes.some(t => t.key === draft.hardwareRequestType)) {
      errors.hardwareRequestType = 'Choose the request type.';
    }
    if ((draft.assetTag || '').trim().length > 80) errors.assetTag = 'Use up to 80 characters.';
    if ((draft.hardwareError || '').trim().length > 255) errors.hardwareError = 'Use up to 255 characters.';
  }
  if (draft.categoryCode === 'SOFTWARE') {
    if (softwareApplications.indexOf(draft.softwareApplication || '') < 0) errors.softwareApplication = 'Choose an application.';
    if (draft.softwareApplication === 'Other') {
      if (!draft.otherSoftware?.trim()) {
        errors.otherSoftware = 'Enter the name of the software.';
      } else if (draft.otherSoftware.trim().length > 120) {
        errors.otherSoftware = 'Use up to 120 characters.';
      }
    }
    if (draft.licenceNeeded !== 'Yes' && draft.licenceNeeded !== 'No') {
      errors.licenceNeeded = 'Specify if a commercial licence is needed.';
    }
    if ((draft.softwareVersion || '').trim().length > 80) errors.softwareVersion = 'Use up to 80 characters.';
    if ((draft.softwareError || '').trim().length > 255) errors.softwareError = 'Use up to 255 characters.';
  }
  if (draft.categoryCode === 'M365') {
    if (m365Services.indexOf(draft.m365ServiceAffected || '') < 0) errors.m365ServiceAffected = 'Choose the affected Microsoft 365 service.';
    if (draft.m365ServiceAffected === 'Other') {
      if (!draft.otherM365Service?.trim()) {
        errors.otherM365Service = 'Enter the name of the service.';
      } else if (draft.otherM365Service.trim().length > 120) {
        errors.otherM365Service = 'Use up to 120 characters.';
      }
    }
    if ((draft.m365WhenStarted || '').trim().length > 100) errors.m365WhenStarted = 'Use up to 100 characters.';
    if ((draft.m365ErrorMessage || '').trim().length > 255) errors.m365ErrorMessage = 'Use up to 255 characters.';
  }
  if (draft.categoryCode === 'ACCESS') {
    if (!draft.accessSystem?.trim() || draft.accessSystem.trim().length > 100) errors.accessSystem = 'Enter the target system or application (1–100 characters).';
    if (accessLevels.indexOf(draft.accessLevel || '') < 0) errors.accessLevel = 'Choose the access level requested.';
    if (accessDurations.indexOf(draft.accessDuration || '') < 0) errors.accessDuration = 'Choose the access duration.';
    if (draft.accessDuration === 'Temporary') {
      if (!draft.accessEndDate?.trim()) {
        errors.accessEndDate = 'Specify the end date or duration period.';
      } else if (draft.accessEndDate.trim().length > 50) {
        errors.accessEndDate = 'Use up to 50 characters.';
      }
    }
    if (!draft.accessJustification?.trim() || draft.accessJustification.trim().length > 1000) errors.accessJustification = 'Provide a business justification (1–1,000 characters).';
    if ((draft.accessSystemOwner || '').trim().length > 120) errors.accessSystemOwner = 'Use up to 120 characters.';
  }
  if (draft.categoryCode === 'USERADMIN') {
    if (!draft.userAdminAccount?.trim() || draft.userAdminAccount.trim().length > 120) {
      errors.userAdminAccount = 'Enter the username or account email to administer (1–120 characters).';
    }
    if (userAdminActions.indexOf(draft.userAdminAction || '') < 0) {
      errors.userAdminAction = 'Choose the action needed.';
    }
    if ((draft.userAdminVerification || '').trim().length > 255) {
      errors.userAdminVerification = 'Use up to 255 characters for verification details.';
    }
  }
  if (draft.categoryCode === 'NETWORK') {
    if (!draft.networkLocation?.trim() || draft.networkLocation.trim().length > 100) {
      errors.networkLocation = 'Enter the affected location or office (1–100 characters).';
    }
    if (networkDevices.indexOf(draft.networkDevice || '') < 0) {
      errors.networkDevice = 'Choose the affected device or network service.';
    }
    if ((draft.networkError || '').trim().length > 255) {
      errors.networkError = 'Use up to 255 characters.';
    }
    if (networkUsersAffected.indexOf(draft.networkUsersAffected || '') < 0) {
      errors.networkUsersAffected = 'Specify how many users are affected.';
    }
  }
  if (draft.categoryCode === 'APPSUPPORT') Object.assign(errors, validateApplicationDetails(draft));
  if (draft.categoryCode === 'HRONBOARDING') Object.assign(errors, validateHROnboardingDetails(draft, currentUserEmail));
  if (draft.categoryCode === 'CLOUDPROVISIONING' || draft.categoryCode === 'CLOUDINFRA' || draft.categoryCode === 'DBA' || draft.categoryCode === 'DEVOPS' || draft.categoryCode === 'DEVSECOPS') Object.assign(errors, validateCloudProvisioningDetails(draft));
  if (draft.categoryCode === 'CHANGEREQUEST') Object.assign(errors, validateChangeRequestDetails(draft.changeRequest || {}));
  if (draft.categoryCode === 'DATAHANDLING') Object.assign(errors, validateDataHandlingDetails(draft.dataHandling || {}));
  if (draft.onBehalfOf && draft.onBehalfOf.trim().length > 255) {
    errors.onBehalfOf = 'Use up to 255 characters for beneficiary.';
  }
  if (draft.changeRequestRef && draft.changeRequestRef.trim().length > 60) {
    errors.changeRequestRef = 'Use up to 60 characters for change reference.';
  }
  if (draft.requestType && draft.requestType !== 'Incident' && draft.requestType !== 'Service Request') {
    errors.requestType = 'Choose Incident or Service Request.';
  }
  const requiresApproval = requiresManagerApproval(draft, category);
  if (requiresApproval && !(draft.categoryCode === 'HRONBOARDING' && draft.onboardingMode === 'Cohort')) {
    const manager = (draft.managerEmail || '').trim().toLowerCase();
    const appRole = draft.categoryCode === 'APPSUPPORT' ? getApplicationApprovalRole(draft.appRequestType, draft.appFeature) : undefined;
    if (appRole) {
      if (!manager) {
        errors.managerEmail = `Enter your ${appRole.toLowerCase()}’s email for approval.`;
      } else if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(manager)) {
        errors.managerEmail = 'Enter a valid work email address (e.g. operator@example.com).';
      } else if (currentUserEmail && manager === currentUserEmail.trim().toLowerCase()) {
        errors.managerEmail = `You cannot approve your own request. Enter your ${appRole.toLowerCase()}’s email.`;
      }
    } else {
      if (!manager) {
        errors.managerEmail = 'Enter your direct line manager’s email for approval.';
      } else if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(manager)) {
        errors.managerEmail = 'Enter a valid work email address (e.g. operator@example.com).';
      } else if (currentUserEmail && manager === currentUserEmail.trim().toLowerCase()) {
        errors.managerEmail = 'You cannot approve your own request. Enter your direct line manager’s email.';
      }
    }
  }
  return errors;
}
export function canCancelRequest(ticket: { status: string }): boolean {
  return ticket.status === 'New' || ticket.status === 'Pending Approval';
}
export function isEscalatedUnassigned(ticket: { status: string; assignedToId?: number; created: string; priority?: string; categoryCode?: string }, nowMs: number): boolean {
  if (ticket.status !== 'New' || ticket.assignedToId) return false;
  const ageMinutes = (nowMs - new Date(ticket.created).getTime()) / (1000 * 60);
  if (ticket.categoryCode === 'APPSUPPORT') {
    return ageMinutes > 10;
  }
  if (ticket.priority === 'P1' || ticket.priority === 'P2') {
    return ageMinutes > 30;
  }
  return ageMinutes > 240;
}
export interface AuditActionRecord {
  id: number;
  actionType: string;
  resultState: string;
  resultMessage?: string;
  ticketId?: number;
  created: string;
  operationId: string;
  actorName?: string;
  actorEmail?: string;
  resolutionCode?: string;
  newImpact?: string;
}

export interface AdminDiagnosticData {
  isAdmin: boolean;
  currentUser: { id: number; title: string; email: string; isSiteAdmin: boolean };
  categories: { code: string; title: string; owningTeamId: number; owningTeamTitle?: string; requiresApproval: boolean }[];
  attachmentPolicy?: AttachmentPolicy;
  processingState?: { lastSubmissionId: number; lastActionId: number; enabled: boolean; sharedMailbox: string };
  recentActions: AuditActionRecord[];
}

export interface OperationsMetrics {
  totalTickets: number;
  openCount: number;
  newCount: number;
  assignedCount: number;
  inProgressCount: number;
  pendingApprovalCount: number;
  resolvedCount: number;
  closedCount: number;
  p1CriticalCount: number;
  p2HighCount: number;
  p3StandardCount: number;
  unassignedCount: number;
  itSupportCount: number;
  appSupportCount: number;
  teamBreakdown?: { [teamId: number]: number };
  slaBreachRiskCount: number;
}

export interface OperatingCalendarPolicy {
  closureEnabled: boolean;
  workingDays: string;
  responseDays: number;
  operatingHours: string;
  holidays: string[];
}

export interface MaintenanceWindow {
  id: number;
  title: string;
  category: 'Maintenance' | 'Freeze' | 'Deployment' | 'Outage';
  status: 'Scheduled' | 'Active' | 'Completed';
  startDateTime: string;
  endDateTime: string;
  affectedSystems: string;
  description: string;
}

export interface OperationsCalendarData {
  policy: OperatingCalendarPolicy;
  events: MaintenanceWindow[];
}

export interface DirectoryUser {
  key: string;
  name: string;
  email: string;
  title?: string;
  department?: string;
}

export interface TicketService {
  getRfcSubsidiaries?(): Promise<{ key: string; text: string }[]>;
  getAttachmentPolicy(): Promise<AttachmentPolicy>;
  getAttachments(ticketId: number): Promise<TicketAttachment[]>;
  stageAttachment(file: File, operationId: string): Promise<StagedAttachment>;
  registerAttachment(ticketId: number, stage: StagedAttachment, actionType?: 'AttachFile' | 'AttachIntakeFile'): Promise<AssignmentReceipt>;
  getCategories(): Promise<Category[]>;
  submit(draft: TicketDraft, operationId: string): Promise<Receipt>;
  getMyRequests(): Promise<RequestSummary[]>;
  confirmRfcReview?(key: string): Promise<void>;
  getApprovals(statusFilter?: 'pending' | 'decided' | 'all', top?: number, reviewId?: number): Promise<ApprovalItem[]>;
  submitApprovalDecision(ticketId: number, expectedVersion: string, decision: 'Approve' | 'Reject', notes: string, operationId: string): Promise<AssignmentReceipt>;
  getAgentTeams(): Promise<number[]>;
  getChangeRegister?(): Promise<AgentTicket[]>;
  getTeamRequests(ticketId?: number, newestFirst?: boolean): Promise<AgentTicket[]>;
  getAssignmentAgents(ticket: AgentTicket): Promise<AssignmentAgent[]>;
  assignToAgent(ticket: AgentTicket, agentId: number, operationId: string): Promise<AssignmentReceipt>;
  assignToSelf(ticket: AgentTicket, operationId: string): Promise<AssignmentReceipt>;
  reassessImpact(ticket: AgentTicket, impact: Impact, reason: string, operationId: string): Promise<AssignmentReceipt>;
  respondToResolution(ticket: RequestSummary, confirm: boolean, operationId: string, reason?: string): Promise<AssignmentReceipt>;
  startWork(ticket: AgentTicket, operationId: string): Promise<AssignmentReceipt>;
  resolve(ticket: AgentTicket, code: string, notes: string, operationId: string): Promise<AssignmentReceipt>;
  getAssignment(operationId: string): Promise<AssignmentReceipt | undefined>;
  getMessages(ticketId: number, internal: boolean): Promise<MessageEntry[]>;
  postMessage(ticketId: number, internal: boolean, text: string, operationId: string): Promise<AssignmentReceipt>;
  isAdminUser(): Promise<boolean>;
  isSuperadminUser?(): boolean;
  getAdminDiagnostics(): Promise<AdminDiagnosticData>;
  getOperationsMetrics(): Promise<OperationsMetrics>;
  getOperationsCalendar(): Promise<OperationsCalendarData>;
  getAllPendingApprovals(): Promise<PendingApprovalOverview[]>;
  nudgeApprover(ticketId: number, operationId: string): Promise<AssignmentReceipt>;
  cancelTicket(ticket: { officialId?: number; version?: string; id?: number }, reason: string, operationId: string): Promise<AssignmentReceipt>;
  searchUsers(query: string): Promise<DirectoryUser[]>;
  handoffToProduct(ticket: AgentTicket, assignee: DirectoryUser, notes: string, operationId: string): Promise<HandoffReceipt>;
  returnFromProduct(ticket: AgentTicket, findings: string, operationId: string, releaseDisposition?: ProductReleaseDisposition): Promise<HandoffReceipt>;
  handoffToDba?(ticket: AgentTicket, scriptNotes: string, operationId: string): Promise<HandoffReceipt>;
  returnFromDba?(ticket: AgentTicket, executionNotes: string, operationId: string): Promise<HandoffReceipt>;
  exportControlledAuditArchive?(): Promise<{ filename: string; bytes: Uint8Array; summary: ControlledAuditSummary }>;
  getQueueDirectories?(): Promise<QueueDirectoryEntry[]>;
  getQueueMembers?(teamId: number): Promise<AssignmentAgent[]>;
  reviewRfc?(ticketId: number, version: string, action: 'VerifyRfc' | 'ReturnRfc' | 'ResubmitRfc' | 'RecordRfcPir' | 'CorrectRfcReference',
    message: string, operationId: string): Promise<AssignmentReceipt>;
  getRfcEvidence?(ticketId: number): Promise<RfcEvidenceEntry[]>;
  recordRfcEvidence?(ticketId: number, version: string, message: string, operationId: string): Promise<AssignmentReceipt>;
  scheduleCabMeeting?(
    ticketId: number,
    expectedVersion: string,
    schedule: CabMeetingScheduleInput,
    operationId: string
  ): Promise<AssignmentReceipt>;
  dispatchCabApprovals?(
    ticketId: number,
    expectedVersion: string,
    approvers: { roleTitle: string; approverName: string; approverEmail: string }[],
    updatedPayloadJson: string,
    notes: string,
    operationId: string
  ): Promise<AssignmentReceipt>;
  approveAndRouteChange?(
    ticketId: number,
    expectedVersion: string,
    targetTeamId: number,
    targetAgentId: number | undefined,
    updatedPayloadJson: string,
    notes: string,
    operationId: string
  ): Promise<AssignmentReceipt>;
}

export interface QueueDirectoryEntry {
  id: number;
  title: string;
  code: string;
}

export interface CabMeetingScheduleInput {
  scheduledStartIso: string;
  scheduledEndIso: string;
  durationMinutes: number;
  attendeeEmails: string[];
  agendaNotes?: string;
  updatedPayloadJson: string;
}

export function legacyProcurementStage(category: string, notes?: string | null): 'ProcurementCollation' | 'PendingCIO' | undefined {
  if (category !== 'HARDWARE' || !notes) return undefined;
  if (notes.startsWith('[Stage: Pending CIO Approval]') || notes.startsWith('[Procurement Collation')) return 'PendingCIO';
  return notes.startsWith('[Stage: Procurement Review]') ? 'ProcurementCollation' : undefined;
}

export interface ApprovalItem extends HardwareDetails, SoftwareDetails, M365Details, AccessDetails, UserAdminDetails, NetworkDetails, ApplicationSupportDetails, HROnboardingDetails, CloudProvisioningDetails {
  id: number;
  ticketNumber: string;
  subject: string;
  description: string;
  categoryCode: string;
  affectedAudience?: AffectedAudience;
  reportedImpact: Impact;
  urgency: Impact;
  created: string;
  requesterName?: string;
  requesterEmail?: string;
  managerEmail: string;
  status: string;
  approvalNeedsReview?: boolean;
  version: string;
  onBehalfOf?: string;
  requestType?: RequestType;
  changeRequestRef?: string;
  changeRequest?: ChangeRequestDetails;
  changeRequestPayload?: string;
  changeWorkflowStage?: string;
  rfcReview?: string;
  dataHandling?: DataHandlingDetails;
  cabMeetingUrl?: string;
  cabMeetingScheduledAt?: string;
  approvalDecision?: 'Approved' | 'Rejected' | string;
  approvalNotes?: string;
  approvedAt?: string;
  approverId?: number;
  approverName?: string;
  approverEmail?: string;
  nativeApprovalState?: 'Pending' | 'Waiting' | 'Applied' | string;
  nativeApprovalId?: string;
  slaPausedAt?: string;
  slaPausedTotalSeconds?: number;
  productReleaseDisposition?: ProductReleaseDisposition;
  dbaHandoffState?: DbaHandoffState;
  priorTicketRef?: string;
  sourceResourceId?: string;
}

export interface PendingApprovalOverview extends ApprovalItem {
  priority?: string;
  ageHours: number;
  approvalDecision?: string;
  approvalNotes?: string;
  procurementStage?: 'LineManager' | 'ProcurementCollation' | 'PendingCIO';
}

export interface AgentTicket extends ResolutionDetails, HardwareDetails, SoftwareDetails, M365Details, AccessDetails, UserAdminDetails, NetworkDetails, ApplicationSupportDetails, HROnboardingDetails, CloudProvisioningDetails {
  id: number; ticketNumber: string; subject: string; description: string; created: string;
  status: string; priority: string; teamId: number; requesterId: number; isOwnRequest: boolean;
  categoryCode?: string;
  requesterName?: string; requesterEmail?: string; managerEmail?: string;
  affectedAudience?: AffectedAudience;
  reportedImpact: Impact; assessedImpact?: Impact; urgency: Impact; isAssignedToMe: boolean;
  canAssignToAgent?: boolean;
  assignedToId?: number; assignedToName?: string; version: string;
  onBehalfOf?: string;
  requestType?: RequestType;
  changeRequestRef?: string;
  changeRequest?: ChangeRequestDetails;
  changeRequestPayload?: string;
  changeWorkflowStage?: string;
  rfcReview?: string;
  dataHandling?: DataHandlingDetails;
  cabMeetingUrl?: string;
  cabMeetingScheduledAt?: string;
  productHandoffState?: ProductHandoffState;
  productAssignee?: string;
  productAssigneeEmail?: string;
  escalatedTeamId?: number;
  productHandoffNotes?: string;
  productFindings?: string;
  slaPausedAt?: string;
  slaPausedTotalSeconds?: number;
  productReleaseDisposition?: ProductReleaseDisposition;
  dbaHandoffState?: DbaHandoffState;
  priorTicketRef?: string;
  sourceResourceId?: string;
}
export function isUnassignedTicket(ticket: AgentTicket): boolean {
  return ticket.status === 'New' && !ticket.assignedToId;
}

export function canReassignTicket(ticket: AgentTicket): boolean {
  return !!ticket.canAssignToAgent && !ticket.isOwnRequest && !!ticket.assignedToId &&
    (ticket.status === 'Assigned' || ticket.status === 'In Progress');
}

export function canHandoffToProduct(ticket: AgentTicket, handoffState?: ProductHandoffState): boolean {
  const state = handoffState || ticket.productHandoffState || 'None';
  return (ticket.categoryCode === 'APPSUPPORT' || !!ticket.appRequestType) &&
    (ticket.status === 'Assigned' || ticket.status === 'In Progress') &&
    state !== 'WithProduct';
}

export function canReturnFromProduct(ticket: AgentTicket, currentUserEmail?: string, handoffState?: ProductHandoffState, assigneeEmail?: string): boolean {
  const state = handoffState || ticket.productHandoffState || 'None';
  if ((ticket.categoryCode !== 'APPSUPPORT' && !ticket.appRequestType) || state !== 'WithProduct') {
    return false;
  }
  if (!currentUserEmail) return true;
  const email = currentUserEmail.toLowerCase();
  const targetEmail = (assigneeEmail || ticket.productAssigneeEmail || ticket.productAssignee || '').toLowerCase();
  const isAssignee = !!targetEmail && targetEmail === email;
  return isAssignee || !!ticket.canAssignToAgent || ticket.isAssignedToMe;
}

export interface ParsedProductHandoff {
  state: ProductHandoffState;
  assigneeName?: string;
  assigneeEmail?: string;
  handoffNotes?: string;
  findings?: string;
  releaseDisposition?: ProductReleaseDisposition;
  timestamp?: string;
}

export function parseProductHandoffFromMessages(messages: MessageEntry[]): ParsedProductHandoff {
  let state: ProductHandoffState = 'None';
  let assigneeName: string | undefined;
  let assigneeEmail: string | undefined;
  let handoffNotes: string | undefined;
  let findings: string | undefined;
  let releaseDisposition: ProductReleaseDisposition | undefined;
  let timestamp: string | undefined;

  for (const msg of messages) {
    const text = msg.text || '';
    const handoffMatch = text.match(/^\[Product Handoff(?: Requested)? -> ([^(]+) \(([^)]+)\)\]:\s*([\s\S]*)$/);
    if (handoffMatch) {
      state = 'WithProduct';
      assigneeName = handoffMatch[1].trim();
      assigneeEmail = handoffMatch[2].trim();
      handoffNotes = handoffMatch[3].trim();
      timestamp = msg.occurredAt;
      continue;
    }
    const returnMatch = text.match(/^\[Product Findings (?:Returned|Submitted)\]:\s*([\s\S]*)$/);
    if (returnMatch) {
      state = 'Returned';
      let rawFindings = returnMatch[1].trim();
      const dispMatch = rawFindings.match(/\[Disposition:\s*(Hotfix|ScheduledRelease)\]/i);
      if (dispMatch) {
        releaseDisposition = dispMatch[1].toLowerCase() === 'scheduledrelease' ? 'ScheduledRelease' : 'Hotfix';
        rawFindings = rawFindings.replace(/\[Disposition:\s*(Hotfix|ScheduledRelease)\]\s*/i, '').trim();
      }
      findings = rawFindings;
      timestamp = msg.occurredAt;
      continue;
    }
  }

  return { state, assigneeName, assigneeEmail, handoffNotes, findings, releaseDisposition, timestamp };
}

export interface ParsedDbaHandoff {
  state: DbaHandoffState;
  scriptNotes?: string;
  executionNotes?: string;
  actorName?: string;
  timestamp?: string;
}

export function canHandoffToDba(ticket: AgentTicket, dbaState?: DbaHandoffState): boolean {
  const state = dbaState || ticket.dbaHandoffState || 'None';
  return (ticket.categoryCode === 'APPSUPPORT' || !!ticket.appRequestType) &&
    (ticket.status === 'Assigned' || ticket.status === 'In Progress') &&
    state !== 'WithDba';
}

export function canReturnFromDba(ticket: AgentTicket, dbaState?: DbaHandoffState): boolean {
  const state = dbaState || ticket.dbaHandoffState || 'None';
  return state === 'WithDba' && (ticket.status === 'Assigned' || ticket.status === 'In Progress' || ticket.status === 'New');
}

export function parseDbaHandoffFromMessages(messages: MessageEntry[]): ParsedDbaHandoff {
  let state: DbaHandoffState = 'None';
  let scriptNotes: string | undefined;
  let executionNotes: string | undefined;
  let actorName: string | undefined;
  let timestamp: string | undefined;

  for (const msg of messages) {
    const text = msg.text || '';
    const handoffMatch = text.match(/^\[DBA SQL Handoff(?: Requested)?\]:\s*([\s\S]*)$/);
    if (handoffMatch) {
      state = 'WithDba';
      scriptNotes = handoffMatch[1].trim();
      actorName = msg.actorName;
      timestamp = msg.occurredAt;
      continue;
    }
    const returnMatch = text.match(/^\[DBA (?:Execution Completed|Execution Outcome Submitted)\]:\s*([\s\S]*)$/);
    if (returnMatch) {
      state = 'Completed';
      executionNotes = returnMatch[1].trim();
      actorName = msg.actorName;
      timestamp = msg.occurredAt;
      continue;
    }
  }

  return { state, scriptNotes, executionNotes, actorName, timestamp };
}

export interface AssignmentAgent {
  id: number; name: string; email: string;
}

export interface AssignmentReceipt {
  id: number; operationId: string; state: string; message: string;
}

export interface HandoffReceipt extends AssignmentReceipt {
  relatedUpdates?: { state: 'Pending' | 'Applied' | 'Failed'; message: string };
}

export interface MessageEntry {
  id: number; sourceActionId: number; text: string; actorName: string; occurredAt: string;
}
