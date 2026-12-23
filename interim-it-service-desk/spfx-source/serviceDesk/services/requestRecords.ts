import { ApplicationSupportRecord, applicationDetailsFromRecord, applicationFields } from '../domain/applicationSupport';
import { parseChangeRequestPayload } from '../domain/changeRequest';
import { AffectedAudience, AccessDetails, AgentTicket, DbaHandoffState, HardwareDetails, HardwareProcurementDetails, Impact, M365Details, NetworkDetails, PendingApprovalOverview, ProductHandoffState, ProductReleaseDisposition, RequestType, SoftwareDetails, UserAdminDetails, legacyProcurementStage } from '../domain/tickets';

export interface HardwareFields { DeviceType?: string; AssetTag?: string; HardwareError?: string; }
export const hardwareDetails = (item: HardwareFields): HardwareDetails => ({ deviceType: item.DeviceType, assetTag: item.AssetTag, hardwareError: item.HardwareError });

export interface SoftwareFields { SoftwareApplication?: string; OtherSoftware?: string; SoftwareVersion?: string; SoftwareError?: string; LicenceNeeded?: 'Yes' | 'No'; }
export const softwareDetails = (item: SoftwareFields): SoftwareDetails => ({
  softwareApplication: item.SoftwareApplication,
  otherSoftware: item.OtherSoftware,
  softwareVersion: item.SoftwareVersion,
  softwareError: item.SoftwareError,
  licenceNeeded: item.LicenceNeeded
});

export interface M365Fields { M365ServiceAffected?: string; OtherM365Service?: string; M365WhenStarted?: string; M365ErrorMessage?: string; }
export const m365Details = (item: M365Fields): M365Details => ({
  m365ServiceAffected: item.M365ServiceAffected,
  otherM365Service: item.OtherM365Service,
  m365WhenStarted: item.M365WhenStarted,
  m365ErrorMessage: item.M365ErrorMessage
});

export interface AccessFields { AccessSystem?: string; AccessLevel?: string; AccessDuration?: 'Permanent' | 'Temporary'; AccessEndDate?: string; AccessJustification?: string; AccessSystemOwner?: string; }
export const accessDetails = (item: AccessFields): AccessDetails => ({
  accessSystem: item.AccessSystem,
  accessLevel: item.AccessLevel,
  accessDuration: item.AccessDuration,
  accessEndDate: item.AccessEndDate,
  accessJustification: item.AccessJustification,
  accessSystemOwner: item.AccessSystemOwner
});

export interface UserAdminFields { UserAdminAccount?: string; UserAdminAction?: string; UserAdminVerification?: string; }
export const userAdminDetails = (item: UserAdminFields): UserAdminDetails => ({
  userAdminAccount: item.UserAdminAccount,
  userAdminAction: item.UserAdminAction,
  userAdminVerification: item.UserAdminVerification
});

export interface NetworkFields { NetworkLocation?: string; NetworkDevice?: string; NetworkError?: string; NetworkUsersAffected?: string; }
export const networkDetails = (item: NetworkFields): NetworkDetails => ({
  networkLocation: item.NetworkLocation,
  networkDevice: item.NetworkDevice,
  networkError: item.NetworkError,
  networkUsersAffected: item.NetworkUsersAffected
});

export interface ResolutionFields { ResolutionCode?: string; ResolutionNotes?: string; ResolvedAt?: string; ClosedAt?: string; AutoClosed?: boolean; ReopenCount?: number; }
export interface QueueItem extends ResolutionFields, HardwareFields, SoftwareFields, M365Fields, AccessFields, UserAdminFields, NetworkFields, ApplicationSupportRecord {
  Id: number; Title: string; TicketNumber: string; Description: string; Created: string;
  CategoryCode?: string;
  Status: string; Priority: string; OwningTeamId: number; RequesterId: number; Requester?: { Title?: string; EMail?: string };
  AffectedAudience?: AffectedAudience; ReportedImpact: Impact; AssessedImpact?: Impact; Urgency: Impact;
  OnBehalfOf?: string; RequestType?: string; ChangeRequestRef?: string;
  ChangeRequestPayload?: string; ChangeWorkflowStage?: string; RfcReview?: string; CabMeetingUrl?: string; CabMeetingScheduledAt?: string;
  EscalatedTeamId?: number; ProductHandoffState?: ProductHandoffState; ProductAssigneeEmail?: string;
  SlaPausedAt?: string; SlaPausedTotalSeconds?: number; ProductReleaseDisposition?: ProductReleaseDisposition; DbaHandoffState?: DbaHandoffState; PriorTicketRef?: string; SourceResourceId?: string;
  AssignedToId?: number; AssignedTo?: { Title?: string }; __metadata?: { etag?: string }; 'odata.etag'?: string; '@odata.etag'?: string;
}
export interface RawPendingApproval extends HardwareFields, SoftwareFields, M365Fields, AccessFields, UserAdminFields, NetworkFields, ApplicationSupportRecord {
  Id: number; Title: string; TicketNumber: string; Description: string; CategoryCode: string;
  Priority?: string; AffectedAudience?: AffectedAudience; ReportedImpact: Impact; Urgency: Impact; Created: string; Status: string; ManagerEmail: string;
  ApprovalDecision?: string;
  // eslint-disable-next-line @rushstack/no-new-null -- SharePoint Note columns return null when empty.
  ApprovalNotes?: string | null;
  OnBehalfOf?: string; RequestType?: string; ChangeRequestRef?: string;
  ChangeRequestPayload?: string; ChangeWorkflowStage?: string; RfcReview?: string; CabMeetingUrl?: string; CabMeetingScheduledAt?: string;
  SlaPausedAt?: string; SlaPausedTotalSeconds?: number; ProductReleaseDisposition?: ProductReleaseDisposition; DbaHandoffState?: DbaHandoffState; PriorTicketRef?: string; SourceResourceId?: string;
  Requester?: { Title?: string; EMail?: string }; __metadata?: { etag?: string }; 'odata.etag'?: string; '@odata.etag'?: string;
}

export function queueTicket(v: QueueItem, userId: number, isAdmin: boolean, leadTeamIds: number[]): AgentTicket {
  return {
    id: v.Id, ticketNumber: v.TicketNumber, subject: v.Title, description: v.Description, categoryCode: v.CategoryCode || (v.AppRequestType ? 'APPSUPPORT' : undefined), ...hardwareDetails(v), ...softwareDetails(v), ...m365Details(v), ...accessDetails(v), ...userAdminDetails(v), ...networkDetails(v), ...applicationDetailsFromRecord(v),
    created: v.Created, status: v.Status, priority: v.Priority, teamId: v.OwningTeamId, requesterId: v.RequesterId,
    escalatedTeamId: v.EscalatedTeamId, productHandoffState: v.ProductHandoffState, productAssigneeEmail: v.ProductAssigneeEmail,
    slaPausedAt: v.SlaPausedAt, slaPausedTotalSeconds: v.SlaPausedTotalSeconds, productReleaseDisposition: v.ProductReleaseDisposition,
    dbaHandoffState: v.DbaHandoffState, priorTicketRef: v.PriorTicketRef, sourceResourceId: v.SourceResourceId,
    affectedAudience: v.AffectedAudience, reportedImpact: v.ReportedImpact, assessedImpact: v.AssessedImpact, urgency: v.Urgency, isAssignedToMe: v.AssignedToId === userId,
    canAssignToAgent: isAdmin || leadTeamIds.indexOf(v.OwningTeamId) >= 0,
    isOwnRequest: v.RequesterId === userId, assignedToId: v.AssignedToId, assignedToName: v.AssignedTo?.Title,
    requesterName: v.Requester?.Title, requesterEmail: v.Requester?.EMail,
    resolutionCode: v.ResolutionCode, resolutionNotes: v.ResolutionNotes, resolvedAt: v.ResolvedAt,
    onBehalfOf: v.OnBehalfOf,
    requestType: v.RequestType as RequestType | undefined,
    changeRequestRef: v.ChangeRequestRef,
    changeRequestPayload: v.ChangeRequestPayload,
    changeRequest: parseChangeRequestPayload(v.ChangeRequestPayload),
    rfcReview: v.RfcReview, changeWorkflowStage: v.ChangeWorkflowStage,
    cabMeetingUrl: v.CabMeetingUrl,
    cabMeetingScheduledAt: v.CabMeetingScheduledAt,
    version: v.__metadata?.etag || v['odata.etag'] || v['@odata.etag'] || ''
  };
}

export function approvalOverview(v: RawPendingApproval, now: number): PendingApprovalOverview {
  const createdTime = new Date(v.Created).getTime();
  const ageHours = Number.isNaN(createdTime) ? 0 : Math.max(0, Math.round(((now - createdTime) / (1000 * 60 * 60)) * 10) / 10);

  const legacyStage = legacyProcurementStage(v.CategoryCode, v.ApprovalNotes);
  const procurementStage = legacyStage || (v.CategoryCode === 'HARDWARE' ? 'LineManager' : undefined);
  let procurement: HardwareProcurementDetails | undefined;
  if (v.CategoryCode === 'HARDWARE') {
    const notes = v.ApprovalNotes || '';
    if (legacyStage === 'PendingCIO') {
      const vendorMatch = notes.match(/Vendor=([^,\n\]]+)/i);
      const costMatch = notes.match(/Cost=([^,\n\]]+)/i);
      const stockMatch = notes.match(/Stock=([^,\n\]]+)/i);
      const cioMatch = notes.match(/CIO=([^,\n\]]+)/i);
      procurement = {
        vendor: vendorMatch ? vendorMatch[1].trim() : undefined,
        estimatedCost: costMatch ? costMatch[1].trim() : undefined,
        availability: stockMatch ? stockMatch[1].trim() : undefined,
        cioEmail: cioMatch ? cioMatch[1].trim() : undefined,
        stage: 'PendingCIO',
        procurementNotes: notes
      };
    } else if (legacyStage === 'ProcurementCollation') {
      procurement = {
        stage: 'ProcurementCollation',
        procurementNotes: notes
      };
    }
  }

  return {
    id: v.Id,
    ticketNumber: v.TicketNumber,
    subject: v.Title,
    description: v.Description,
    categoryCode: v.CategoryCode,
    priority: v.Priority,
    affectedAudience: v.AffectedAudience,
    reportedImpact: v.ReportedImpact,
    urgency: v.Urgency,
    created: v.Created,
    ageHours,
    requesterName: v.Requester?.Title,
    requesterEmail: v.Requester?.EMail,
    managerEmail: v.ManagerEmail,
    status: v.Status,
    approvalDecision: v.ApprovalDecision,
    approvalNotes: v.ApprovalNotes ?? undefined,
    procurementStage,
    approvalNeedsReview: !!legacyStage,
    hardwareProcurement: procurement,
    onBehalfOf: v.OnBehalfOf,
    requestType: v.RequestType as RequestType | undefined,
    changeRequestRef: v.ChangeRequestRef,
    changeRequestPayload: v.ChangeRequestPayload,
    changeRequest: parseChangeRequestPayload(v.ChangeRequestPayload),
    rfcReview: v.RfcReview, changeWorkflowStage: v.ChangeWorkflowStage,
    cabMeetingUrl: v.CabMeetingUrl,
    cabMeetingScheduledAt: v.CabMeetingScheduledAt,
    slaPausedAt: v.SlaPausedAt,
    slaPausedTotalSeconds: v.SlaPausedTotalSeconds,
    productReleaseDisposition: v.ProductReleaseDisposition,
    dbaHandoffState: v.DbaHandoffState,
    priorTicketRef: v.PriorTicketRef,
    sourceResourceId: v.SourceResourceId,
    ...hardwareDetails(v),
    ...softwareDetails(v),
    ...m365Details(v),
    ...accessDetails(v),
    ...userAdminDetails(v),
    ...networkDetails(v),
    ...applicationDetailsFromRecord(v),
    version: v.__metadata?.etag || v['odata.etag'] || v['@odata.etag'] || ''
  };
}

export const queueSelect = `Id,Title,TicketNumber,CategoryCode,Description,DeviceType,AssetTag,HardwareError,SoftwareApplication,OtherSoftware,SoftwareVersion,SoftwareError,LicenceNeeded,M365ServiceAffected,OtherM365Service,M365WhenStarted,M365ErrorMessage,AccessSystem,AccessLevel,AccessDuration,AccessEndDate,AccessJustification,AccessSystemOwner,UserAdminAccount,UserAdminAction,UserAdminVerification,NetworkLocation,NetworkDevice,NetworkError,NetworkUsersAffected,${applicationFields.map(field => field.column).join(',')},Created,Status,Priority,AffectedAudience,ReportedImpact,AssessedImpact,Urgency,ResolutionCode,ResolutionNotes,ResolvedAt,OwningTeamId,EscalatedTeamId,ProductHandoffState,ProductAssigneeEmail,SlaPausedAt,SlaPausedTotalSeconds,ProductReleaseDisposition,DbaHandoffState,PriorTicketRef,SourceResourceId,RequesterId,Requester/Title,Requester/EMail,AssignedToId,AssignedTo/Title,OnBehalfOf,RequestType,ChangeRequestRef,ChangeRequestPayload,ChangeWorkflowStage,RfcReview,CabMeetingUrl,CabMeetingScheduledAt`;

export const approvalSelect = `Id,Title,TicketNumber,Description,CategoryCode,Priority,AffectedAudience,ReportedImpact,Urgency,Created,Status,ManagerEmail,ApprovalDecision,ApprovalNotes,OnBehalfOf,RequestType,ChangeRequestRef,ChangeRequestPayload,ChangeWorkflowStage,RfcReview,CabMeetingUrl,CabMeetingScheduledAt,SlaPausedAt,SlaPausedTotalSeconds,ProductReleaseDisposition,DbaHandoffState,PriorTicketRef,SourceResourceId,DeviceType,AssetTag,HardwareError,SoftwareApplication,OtherSoftware,SoftwareVersion,SoftwareError,LicenceNeeded,M365ServiceAffected,OtherM365Service,M365WhenStarted,M365ErrorMessage,AccessSystem,AccessLevel,AccessDuration,AccessEndDate,AccessJustification,AccessSystemOwner,UserAdminAccount,UserAdminAction,UserAdminVerification,NetworkLocation,NetworkDevice,NetworkError,NetworkUsersAffected,${applicationFields.map(field => field.column).join(',')},Requester/Title,Requester/EMail`;
