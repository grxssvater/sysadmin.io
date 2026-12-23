import { SharePointAuditCollection } from './SharePointAuditCollection';
import { HardwareFields, SoftwareFields, M365Fields, AccessFields, UserAdminFields, NetworkFields, ResolutionFields, QueueItem, RawPendingApproval, hardwareDetails, softwareDetails, m365Details, accessDetails, userAdminDetails, networkDetails, queueTicket, approvalOverview, queueSelect, approvalSelect } from './requestRecords';
import { AttachmentPolicy, StagedAttachment, TicketAttachment, attachmentDisplayName, validateAttachment } from '../domain/attachments';
import { ApplicationSupportRecord, applicationFieldsFor, applicationFields, applicationDetailsFromRecord } from '../domain/applicationSupport';
import { parseEvidenceRow, RawRfcEvidenceRow, RfcEvidenceEntry } from '../domain/rfcEvidence';
import { parseChangeRequestPayload } from '../domain/changeRequest';
import { buildControlledAuditArchive } from '../domain/auditExport';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { AffectedAudience, AdminDiagnosticData, AuditActionRecord, AgentTicket, ApprovalItem, AssignmentAgent, AssignmentReceipt, CabMeetingScheduleInput, Category, ControlledAuditSummary, DbaHandoffState, DirectoryUser, HandoffReceipt, Impact, MaintenanceWindow, MessageEntry, OperatingCalendarPolicy, OperationsCalendarData, OperationsMetrics, PendingApprovalOverview, ProductHandoffState, ProductReleaseDisposition, QueueDirectoryEntry, Receipt, RequestSummary, RequestType, TicketDraft, TicketService, canReassignTicket, isUnassignedTicket, legacyProcurementStage, resolutionCodes, ticketNumber, validateDraft } from '../domain/tickets';

interface Submission extends HardwareFields, SoftwareFields, M365Fields, AccessFields, UserAdminFields, NetworkFields, ApplicationSupportRecord {
  Id: number; Created: string; OperationId: string; Title: string; Description: string;
  CategoryCode: string; AffectedAudience?: AffectedAudience; ReportedImpact: Impact; Urgency: Impact; ManagerEmail?: string;
  OnBehalfOf?: string; RequestType?: string; ChangeRequestRef?: string;
  ChangeRequestPayload?: string; ChangeWorkflowStage?: string; RfcReview?: string;
  PriorTicketRef?: string; SourceResourceId?: string;
}
interface RegisterItem extends ResolutionFields { __metadata?: { etag?: string }; Id: number; SourceSubmissionId: string; Status: string; Priority?: string; AssessedImpact?: Impact; ProcessingComplete: boolean; OnBehalfOf?: string; RequestType?: string; ChangeRequestRef?: string; ChangeRequestPayload?: string; ChangeWorkflowStage?: string; RfcReview?: string; CabMeetingUrl?: string; CabMeetingScheduledAt?: string; AssignedToId?: number; AssignedTo?: { Title?: string }; ManagerEmail?: string; ProductHandoffState?: ProductHandoffState; SlaPausedAt?: string; SlaPausedTotalSeconds?: number; ProductReleaseDisposition?: ProductReleaseDisposition; DbaHandoffState?: DbaHandoffState; PriorTicketRef?: string; SourceResourceId?: string; }

export class SharePointTicketService implements TicketService {
  private readonly searchUsersCache = new Map<string, { timestamp: number; users: DirectoryUser[] }>();

  public constructor(
    private readonly client: SPHttpClient,
    private readonly siteUrl: string,
    private readonly userId: number,
    private readonly userEmail?: string
  ) {}

  public isSuperadminUser(): boolean {
    return false;
  }

  private url(list: string, query: string): string {
    return `${this.siteUrl}/_api/web/lists/getbytitle('${list}')/items${query}`;
  }
  private async read<T>(url: string, allowForbidden = false, verbose = false): Promise<T[]> {
    const response = await this.client.get(url, SPHttpClient.configurations.v1, { headers: { Accept: verbose ? 'application/json;odata=verbose' : 'application/json;odata=nometadata', 'odata-version': '' } });
    if (allowForbidden && (response.status === 403 || response.status === 404)) return [];
    await this.check(response);
    const body: { value?: T[]; d?: { results?: T[] } } = await response.json();
    const rows = body.value || body.d?.results;
    if (!Array.isArray(rows)) throw new Error('SharePoint returned an unexpected response. Refresh to retry.');
    return rows;
  }
  private async check(response: SPHttpClientResponse): Promise<void> {
    if (!response.ok) {
      if (response.status === 401 || response.status === 403) throw new Error('You do not have access. Contact the service desk owner.');
      if (response.status === 404) throw new Error('Ticket intake is not available on this site yet.');
      throw new Error('SharePoint could not complete this action. Try again with the same request.');
    }
  }
  public async getAttachmentPolicy(): Promise<AttachmentPolicy> {
    const rows = await this.read<{ Enabled: boolean; AllowedExtensions?: string }>(this.url('SD Attachment Policy', '?$select=Enabled,AllowedExtensions&$top=2'));
    if (rows.length !== 1) throw new Error('Attachment policy is unavailable. Contact the service desk.');
    return { enabled: rows[0].Enabled === true, extensions: (rows[0].AllowedExtensions || '').split(',').map(v => v.trim().toLowerCase()).filter(Boolean) };
  }
  public async getAttachments(ticketId: number): Promise<TicketAttachment[]> {
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647) throw new Error('Invalid request.');
    const files = await this.read<{ FileName: string; ServerRelativeUrl: string }>(this.url('SD Requests', `(${ticketId})/AttachmentFiles?$select=FileName,ServerRelativeUrl`));
    const site = new URL(this.siteUrl);
    return files.map(file => {
      if (!file.ServerRelativeUrl.startsWith(`${site.pathname}/Lists/SDRequests/Attachments/${ticketId}/`)) throw new Error('Unexpected attachment location.');
      return { name: attachmentDisplayName(file.FileName), url: site.origin + file.ServerRelativeUrl.split('/').map(encodeURIComponent).join('/') };
    });
  }
  public async stageAttachment(file: File, operationId: string): Promise<StagedAttachment> {
    this.validateOperation(operationId);
    const error = validateAttachment(file, await this.getAttachmentPolicy(), 0);
    if (error) throw new Error(error);
    const storedName = `${operationId}_${file.name}`;
    const folder = `${new URL(this.siteUrl).pathname}/SDUploadStaging/User-${this.userId}`;
    const root = `${this.siteUrl}/_api/web/GetFolderByServerRelativeUrl('${folder}')/Files`;
    const lookup = async (): Promise<number | undefined> => {
      const rows = await this.read<{ ListItemAllFields?: { Id: number } }>(`${root}?$select=Name,ListItemAllFields/Id&$expand=ListItemAllFields&$filter=Name eq '${storedName}'&$top=1`);
      return rows[0]?.ListItemAllFields?.Id;
    };
    let itemId = await lookup();
    if (!itemId) {
      try {
        const result = await this.client.post(`${root}/add(url='${storedName}',overwrite=false)`, SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/octet-stream', 'odata-version': '' }, body: file
        });
        await this.check(result);
      } catch (error) {
        itemId = await lookup().catch(() => undefined);
        if (!itemId) throw error;
      }
      itemId = itemId || await lookup();
    }
    if (!itemId) throw new Error('Upload could not be confirmed. Retry the same file.');
    return { itemId, operationId, storedName };
  }
  public async registerAttachment(ticketId: number, stage: StagedAttachment, actionType: 'AttachFile' | 'AttachIntakeFile' = 'AttachFile'): Promise<AssignmentReceipt> {
    this.validateOperation(stage.operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647 || !Number.isInteger(stage.itemId) || stage.itemId < 1 || stage.itemId > 2147483647) throw new Error('Invalid attachment registration.');
    const existing = await this.getAssignment(stage.operationId);
    if (existing) return existing;
    const title = actionType === 'AttachIntakeFile' ? 'Attach intake file' : 'Attach file';
    const body = { listItemCreateInfo: { FolderPath: { DecodedUrl: `${this.siteUrl}/Lists/SDActions/User-${this.userId}` }, UnderlyingObjectType: 0 },
      formValues: [ { FieldName: 'Title', FieldValue: title }, { FieldName: 'OperationId', FieldValue: stage.operationId },
        { FieldName: 'ActionType', FieldValue: actionType }, { FieldName: 'TicketId', FieldValue: String(ticketId) },
        { FieldName: 'StagedItemId', FieldValue: String(stage.itemId) }, { FieldName: 'ExpectedVersion', FieldValue: 'append' } ], bNewDocumentUpdate: false };
    try {
      const result = await this.client.post(`${this.siteUrl}/_api/web/lists/getbytitle('SD Actions')/AddValidateUpdateItemUsingPath`, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'odata-version': '' }, body: JSON.stringify(body)
      });
      await this.check(result);
      const data: { value?: { HasException?: boolean }[] } = await result.json();
      if (!data.value?.length || data.value.some(field => field.HasException)) throw new Error('Could not register the attachment. Retry the same file.');
    } catch (error) {
      const recovered = await this.getAssignment(stage.operationId).catch(() => undefined);
      if (recovered) return recovered;
      throw error;
    }
    return await this.getAssignment(stage.operationId) || { id: 0, operationId: stage.operationId, state: 'Pending', message: 'Uploaded privately. Validation is pending.' };
  }
  public async getCategories(): Promise<Category[]> {
    const isAdmin = await this.isAdminUser().catch(() => false);
    const filter = isAdmin ? '' : '&$filter=Active eq 1';
    const values = await this.read<{ Title: string; CategoryCode: string; RequiresApproval?: boolean; Active?: boolean }>(
      this.url('SD Categories', `?$select=Title,CategoryCode,RequiresApproval,Active${filter}&$top=100`)
    );
    const seen = new Set<string>();
    const result: Category[] = [];
    for (const v of values) {
      if (v.CategoryCode && !seen.has(v.CategoryCode)) {
        seen.add(v.CategoryCode);
        result.push({ code: v.CategoryCode, title: v.Title, requiresApproval: Boolean(v.RequiresApproval) });
      }
    }
    return result;
  }
  private receipt(item: Submission): Receipt {
    return { id: item.Id, created: item.Created, operationId: item.OperationId, ticketNumber: ticketNumber(item.Id, item.Created) };
  }
  private async find(operationId: string): Promise<Submission | undefined> {
    const found = await this.read<Submission>(this.url('SD Submissions', `?$select=Id,Created,OperationId&$filter=OperationId eq '${operationId}' and AuthorId eq ${this.userId}&$top=1`));
    return found[0];
  }
  public async submit(draft: TicketDraft, operationId: string): Promise<Receipt> {
    if (Object.keys(validateDraft(draft)).length) throw new Error('Check the required fields before submitting.');
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(operationId)) throw new Error('Invalid operation ID. Refresh before starting a new request.');
    const existing = await this.find(operationId);
    if (existing) return this.receipt(existing);
    try {
      const response = await this.client.post(`${this.siteUrl}/_api/web/lists/getbytitle('SD Submissions')/AddValidateUpdateItemUsingPath`, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'odata-version': '' },
        body: JSON.stringify({
          listItemCreateInfo: { FolderPath: { DecodedUrl: `${this.siteUrl}/Lists/SDSubmissions/User-${this.userId}` }, UnderlyingObjectType: 0 },
          formValues: [
            { FieldName: 'Title', FieldValue: draft.subject.trim() }, { FieldName: 'Description', FieldValue: draft.description.trim() },
            { FieldName: 'CategoryCode', FieldValue: draft.categoryCode },
            ...(draft.categoryCode === 'APPSUPPORT' ? applicationFieldsFor(draft.appRequestType).map(field => ({ FieldName: field.column, FieldValue: field.kind === 'date' && draft[field.key] ? new Date(draft[field.key] as string).toISOString() : (draft[field.key] || '').trim() })) : []),
            ...(draft.categoryCode === 'HARDWARE' || draft.categoryCode === 'HRONBOARDING' ? [
              { FieldName: 'DeviceType', FieldValue: (draft.deviceType || '').trim() },
              { FieldName: 'AssetTag', FieldValue: (draft.assetTag || '').trim() },
              { FieldName: 'HardwareError', FieldValue: draft.hardwareRequestType === 'Procurement' ? 'Asset Procurement Request' : (draft.hardwareError || '').trim() }
            ] : []),
            ...(draft.categoryCode === 'SOFTWARE' ? [
              { FieldName: 'SoftwareApplication', FieldValue: (draft.softwareApplication || '').trim() },
              { FieldName: 'OtherSoftware', FieldValue: (draft.otherSoftware || '').trim() },
              { FieldName: 'SoftwareVersion', FieldValue: (draft.softwareVersion || '').trim() },
              { FieldName: 'SoftwareError', FieldValue: (draft.softwareError || '').trim() },
              { FieldName: 'LicenceNeeded', FieldValue: draft.licenceNeeded || 'No' }
            ] : []),
            ...(draft.categoryCode === 'M365' ? [
              { FieldName: 'M365ServiceAffected', FieldValue: (draft.m365ServiceAffected || '').trim() },
              { FieldName: 'OtherM365Service', FieldValue: (draft.otherM365Service || '').trim() },
              { FieldName: 'M365WhenStarted', FieldValue: (draft.m365WhenStarted || '').trim() },
              { FieldName: 'M365ErrorMessage', FieldValue: (draft.m365ErrorMessage || '').trim() }
            ] : []),
            ...(draft.categoryCode === 'ACCESS' ? [
              { FieldName: 'AccessSystem', FieldValue: (draft.accessSystem || '').trim() },
              { FieldName: 'AccessLevel', FieldValue: (draft.accessLevel || '').trim() },
              { FieldName: 'AccessDuration', FieldValue: draft.accessDuration || 'Permanent' },
              { FieldName: 'AccessEndDate', FieldValue: (draft.accessEndDate || '').trim() },
              { FieldName: 'AccessJustification', FieldValue: (draft.accessJustification || '').trim() },
              { FieldName: 'AccessSystemOwner', FieldValue: (draft.accessSystemOwner || '').trim() }
            ] : []),
            ...(draft.categoryCode === 'USERADMIN' ? [
              { FieldName: 'UserAdminAccount', FieldValue: (draft.userAdminAccount || '').trim() },
              { FieldName: 'UserAdminAction', FieldValue: (draft.userAdminAction || '').trim() },
              { FieldName: 'UserAdminVerification', FieldValue: (draft.userAdminVerification || '').trim() }
            ] : []),
            ...(draft.categoryCode === 'NETWORK' ? [
              { FieldName: 'NetworkLocation', FieldValue: (draft.networkLocation || '').trim() },
              { FieldName: 'NetworkDevice', FieldValue: (draft.networkDevice || '').trim() },
              { FieldName: 'NetworkError', FieldValue: (draft.networkError || '').trim() },
              { FieldName: 'NetworkUsersAffected', FieldValue: (draft.networkUsersAffected || '').trim() }
            ] : []), { FieldName: 'ReportedImpact', FieldValue: draft.reportedImpact },
            ...(draft.affectedAudience ? [{ FieldName: 'AffectedAudience', FieldValue: draft.affectedAudience }] : []),
            { FieldName: 'Urgency', FieldValue: draft.urgency }, { FieldName: 'OperationId', FieldValue: operationId },
            { FieldName: 'ManagerEmail', FieldValue: draft.managerEmail?.trim() || '' },
            ...(draft.onBehalfOf ? [{ FieldName: 'OnBehalfOf', FieldValue: draft.onBehalfOf.trim() }] : []),
            ...(draft.requestType ? [{ FieldName: 'RequestType', FieldValue: draft.requestType }] : []),
            ...(draft.changeRequestRef ? [{ FieldName: 'ChangeRequestRef', FieldValue: draft.changeRequestRef.trim() }] : []),
            ...(draft.priorTicketRef ? [{ FieldName: 'PriorTicketRef', FieldValue: draft.priorTicketRef.trim().toUpperCase() }] : []),
            ...(draft.sourceResourceId ? [{ FieldName: 'SourceResourceId', FieldValue: draft.sourceResourceId.trim() }] : []),
            ...(draft.categoryCode === 'CHANGEREQUEST' && draft.changeRequestPayload ? [
              { FieldName: 'ChangeRequestPayload', FieldValue: draft.changeRequestPayload },
              { FieldName: 'ChangeWorkflowStage', FieldValue: draft.changeWorkflowStage || 'ComplianceReview' }
            ] : [])
          ],
          bNewDocumentUpdate: false
        })
      });
      await this.check(response);
      const result: { value: { HasException: boolean; ErrorMessage?: string }[] } = await response.json();
      if (result.value.some(v => v.HasException)) throw new Error('SharePoint could not save this request. Check the fields and retry with the same operation.');
      const saved = await this.find(operationId);
      if (!saved) throw new Error('Your save could not be confirmed. Retry this request before starting another.');
      return this.receipt(saved);
    } catch (error) {
      // A successful write may have lost its response. Never create a fresh operation on retry.
      const recovered = await this.find(operationId).catch(() => undefined);
      if (recovered) return this.receipt(recovered);
      throw error;
    }
  }
  public async getMyRequests(): Promise<RequestSummary[]> {
    const submissions = await this.read<Submission>(this.url('SD Submissions', `?$select=Id,Created,OperationId,Title,Description,CategoryCode,AffectedAudience,ReportedImpact,Urgency,DeviceType,AssetTag,HardwareError,SoftwareApplication,OtherSoftware,SoftwareVersion,SoftwareError,LicenceNeeded,M365ServiceAffected,OtherM365Service,M365WhenStarted,M365ErrorMessage,AccessSystem,AccessLevel,AccessDuration,AccessEndDate,AccessJustification,AccessSystemOwner,UserAdminAccount,UserAdminAction,UserAdminVerification,NetworkLocation,NetworkDevice,NetworkError,NetworkUsersAffected,OnBehalfOf,RequestType,ChangeRequestRef,ChangeRequestPayload,ChangeWorkflowStage,PriorTicketRef,SourceResourceId,${applicationFields.map(field => field.column).join(',')}&$filter=AuthorId eq ${this.userId} and FSObjType eq 0&$orderby=Id desc&$top=100`));
    if (!submissions.length) return [];
    // The register is secured by SharePoint. The filter only narrows already authorised records.
    const official = await this.read<RegisterItem>(this.url('SD Requests', `?$select=Id,SourceSubmissionId,Status,Priority,AssessedImpact,ResolutionCode,ResolutionNotes,ResolvedAt,ClosedAt,AutoClosed,ReopenCount,ProcessingComplete,OnBehalfOf,RequestType,ChangeRequestRef,ChangeRequestPayload,ChangeWorkflowStage,RfcReview,CabMeetingUrl,CabMeetingScheduledAt,AssignedToId,AssignedTo/Title,ManagerEmail,ProductHandoffState,SlaPausedAt,SlaPausedTotalSeconds,ProductReleaseDisposition,DbaHandoffState,PriorTicketRef,SourceResourceId&$expand=AssignedTo&$filter=RequesterId eq ${this.userId}&$orderby=Id desc&$top=100`), true, true);
    const indexed = new Map(official.map(v => [v.SourceSubmissionId, v]));
    return submissions.map(s => {
      const record = indexed.get(String(s.Id));
      const payloadRaw = record?.ChangeRequestPayload || s.ChangeRequestPayload;
      return ({ ...this.receipt(s), subject: s.Title, description: s.Description, ...hardwareDetails(s), ...softwareDetails(s), ...m365Details(s), ...accessDetails(s), ...userAdminDetails(s), ...networkDetails(s), ...applicationDetailsFromRecord(s),
      categoryCode: s.CategoryCode, affectedAudience: s.AffectedAudience, reportedImpact: s.ReportedImpact, urgency: s.Urgency, assessedImpact: record?.AssessedImpact,
      status: (record?.ProcessingComplete ? record?.Status : undefined) || 'Received - routing pending', priority: record?.Priority, officialId: record?.ProcessingComplete ? record?.Id : undefined,
      resolutionCode: record?.ResolutionCode, resolutionNotes: record?.ResolutionNotes, resolvedAt: record?.ResolvedAt, closedAt: record?.ClosedAt, autoClosed: record?.AutoClosed, reopenCount: record?.ReopenCount,
      onBehalfOf: record?.OnBehalfOf || s.OnBehalfOf,
      requestType: (record?.RequestType || s.RequestType) as RequestType | undefined,
      changeRequestRef: record?.ChangeRequestRef || s.ChangeRequestRef,
      changeRequestPayload: payloadRaw,
      changeRequest: parseChangeRequestPayload(payloadRaw),
      rfcReview: record?.RfcReview, changeWorkflowStage: record?.ChangeWorkflowStage || s.ChangeWorkflowStage,
      cabMeetingUrl: record?.CabMeetingUrl,
      cabMeetingScheduledAt: record?.CabMeetingScheduledAt,
      assignedToId: record?.AssignedToId,
      assignedToName: record?.AssignedTo?.Title,
      managerEmail: s.ManagerEmail || record?.ManagerEmail,
      productHandoffState: record?.ProductHandoffState,
      slaPausedAt: record?.SlaPausedAt,
      slaPausedTotalSeconds: record?.SlaPausedTotalSeconds,
      productReleaseDisposition: record?.ProductReleaseDisposition,
      dbaHandoffState: record?.DbaHandoffState,
      priorTicketRef: record?.PriorTicketRef || s.PriorTicketRef,
      sourceResourceId: record?.SourceResourceId || s.SourceResourceId,
      version: record?.__metadata?.etag });
    });
  }
  public async confirmRfcReview(key: string): Promise<void> {
    const result = await this.client.post(`${this.siteUrl}/_api/web/lists/getbytitle('SD RFC Confirmations')/AddValidateUpdateItemUsingPath`, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'odata-version': '' },
      body: JSON.stringify({
        listItemCreateInfo: { FolderPath: { DecodedUrl: `${this.siteUrl}/SDRfcConfirmations/User-${this.userId}` }, UnderlyingObjectType: 0 },
        formValues: [{ FieldName: 'Title', FieldValue: key }], bNewDocumentUpdate: false
      })
    });
    await this.check(result);
    const body: { value?: { HasException: boolean }[] } = await result.json();
    if (!body.value?.length || body.value.some(v => v.HasException)) throw new Error('Could not record this review.');
  }

  public async getApprovals(statusFilter: 'pending' | 'decided' | 'all' = 'all', top = 100, reviewId?: number): Promise<ApprovalItem[]> {
    const safeTop = Number.isInteger(top) && top > 0 && top <= 5000 ? top : 100;
    interface RawApproval extends HardwareFields, SoftwareFields, M365Fields, AccessFields, UserAdminFields, NetworkFields, ApplicationSupportRecord {
      Id: number; Title: string; TicketNumber: string; Description: string; CategoryCode: string;
      AffectedAudience?: AffectedAudience; ReportedImpact: Impact; Urgency: Impact; Created: string; Status: string; ManagerEmail: string;
      ApprovalNotes?: string | null; ApprovalDecision?: string | null; ApprovedAt?: string | null;
      ApproverId?: number | null; Approver?: { Title?: string; EMail?: string };
      NativeApprovalState?: string | null; NativeApprovalId?: string | null;
      OnBehalfOf?: string; RequestType?: string; ChangeRequestRef?: string;
      ChangeRequestPayload?: string; ChangeWorkflowStage?: string; RfcReview?: string; CabMeetingUrl?: string; CabMeetingScheduledAt?: string;
      SlaPausedAt?: string; SlaPausedTotalSeconds?: number; ProductReleaseDisposition?: ProductReleaseDisposition; DbaHandoffState?: DbaHandoffState; PriorTicketRef?: string; SourceResourceId?: string;
      Requester?: { Title?: string; EMail?: string }; __metadata?: { etag?: string }; 'odata.etag'?: string; '@odata.etag'?: string;
    }
    const isAdmin = await this.isAdminUser().catch(() => false);
    let filter = `ProcessingComplete eq 1 and Status eq 'Pending Approval' and ManagerPrincipalId eq ${this.userId}`;
    if (statusFilter === 'decided') {
      filter = `ProcessingComplete eq 1 and Status ne 'Pending Approval' and (ManagerPrincipalId eq ${this.userId} or ApproverId eq ${this.userId})`;
    } else if (statusFilter === 'all') {
      filter = `ProcessingComplete eq 1 and (ManagerPrincipalId eq ${this.userId} or ApproverId eq ${this.userId}) and (Status eq 'Pending Approval' or ApprovalDecision ne null)`;
    }
    if (isAdmin) {
      if (statusFilter === 'pending') {
        filter = `ProcessingComplete eq 1 and Status eq 'Pending Approval'`;
      } else if (statusFilter === 'decided') {
        filter = `ProcessingComplete eq 1 and Status ne 'Pending Approval' and (ApprovalDecision ne null or Status eq 'Rejected' or Status eq 'New' or Status eq 'Assigned' or Status eq 'In Progress' or Status eq 'Resolved' or Status eq 'Closed')`;
      } else {
        filter = `ProcessingComplete eq 1 and (Status eq 'Pending Approval' or ApprovalDecision ne null or Status eq 'Rejected')`;
      }
    }
    if (reviewId !== undefined) {
      if (!Number.isSafeInteger(reviewId) || reviewId < 1 || reviewId > 2147483647) throw new Error('Invalid request number.');
      filter = `Id eq ${reviewId} and ProcessingComplete eq 1 and CategoryCode eq 'CHANGEREQUEST' and Status eq 'Pending Approval'`;
    }
    const items = await this.read<RawApproval>(
      this.url('SD Requests', `?$select=Id,Title,TicketNumber,Description,CategoryCode,AffectedAudience,ReportedImpact,Urgency,Created,Status,ManagerEmail,ApprovalNotes,ApprovalDecision,ApprovedAt,ApproverId,NativeApprovalState,NativeApprovalId,OnBehalfOf,RequestType,ChangeRequestRef,ChangeRequestPayload,ChangeWorkflowStage,RfcReview,CabMeetingUrl,CabMeetingScheduledAt,SlaPausedAt,SlaPausedTotalSeconds,ProductReleaseDisposition,DbaHandoffState,PriorTicketRef,SourceResourceId,DeviceType,AssetTag,HardwareError,SoftwareApplication,OtherSoftware,SoftwareVersion,SoftwareError,LicenceNeeded,M365ServiceAffected,OtherM365Service,M365WhenStarted,M365ErrorMessage,AccessSystem,AccessLevel,AccessDuration,AccessEndDate,AccessJustification,AccessSystemOwner,UserAdminAccount,UserAdminAction,UserAdminVerification,NetworkLocation,NetworkDevice,NetworkError,NetworkUsersAffected,${applicationFields.map(field => field.column).join(',')},Requester/Title,Requester/EMail,Approver/Title,Approver/EMail&$expand=Requester,Approver&$filter=${encodeURIComponent(filter)}&$orderby=Id desc&$top=${safeTop}`),
      true,
      true
    );
    return items.map(v => ({
      id: v.Id,
      ticketNumber: v.TicketNumber,
      subject: v.Title,
      description: v.Description,
      categoryCode: v.CategoryCode,
      affectedAudience: v.AffectedAudience, reportedImpact: v.ReportedImpact,
      urgency: v.Urgency,
      created: v.Created,
      requesterName: v.Requester?.Title,
      requesterEmail: v.Requester?.EMail,
      managerEmail: v.ManagerEmail,
      status: v.Status,
      approvalNeedsReview: !!legacyProcurementStage(v.CategoryCode, v.ApprovalNotes),
      onBehalfOf: v.OnBehalfOf,
      requestType: v.RequestType as RequestType | undefined,
      changeRequestRef: v.ChangeRequestRef,
      changeRequestPayload: v.ChangeRequestPayload,
      changeRequest: parseChangeRequestPayload(v.ChangeRequestPayload),
      rfcReview: v.RfcReview, changeWorkflowStage: v.ChangeWorkflowStage,
      cabMeetingUrl: v.CabMeetingUrl,
      cabMeetingScheduledAt: v.CabMeetingScheduledAt,
      approvalDecision: v.ApprovalDecision || undefined,
      approvalNotes: v.ApprovalNotes || undefined,
      approvedAt: v.ApprovedAt || undefined,
      approverId: v.ApproverId || undefined,
      approverName: v.Approver?.Title || undefined,
      approverEmail: v.Approver?.EMail || undefined,
      nativeApprovalState: v.NativeApprovalState || undefined,
      nativeApprovalId: v.NativeApprovalId || undefined,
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
      ...networkDetails(v), ...applicationDetailsFromRecord(v),
      version: v.__metadata?.etag || v['odata.etag'] || v['@odata.etag'] || ''
    }));
  }
  public async getAllPendingApprovals(): Promise<PendingApprovalOverview[]> {
    const filter = `ProcessingComplete eq 1 and Status eq 'Pending Approval'`;
    const items = await this.read<RawPendingApproval>(
      this.url('SD Requests', `?$select=${approvalSelect}&$expand=Requester&$filter=${encodeURIComponent(filter)}&$orderby=Created desc&$top=100`),
      true,
      true
    ).catch(() => []);

    const now = Date.now();
    return items.map(v => approvalOverview(v, now));
  }
  public async nudgeApprover(ticketId: number, operationId: string): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647) {
      throw new Error('Invalid request reference.');
    }
    return this.saveAction(operationId, {
      Title: 'Nudge approver',
      ActionType: 'NudgeApprover',
      TicketId: String(ticketId),
      ExpectedVersion: 'nudge',
      MessageText: 'Approval reminder requested by operations lead.'
    });
  }
  private async getQueueRoles(): Promise<{ teams: number[]; leadTeamIds: number[] }> {
    const isAdmin = await this.isAdminUser().catch(() => false);
    const [groups, categories] = await Promise.all([
      this.read<{ Id: number; Title: string }>(`${this.siteUrl}/_api/web/currentuser/groups?$select=Id,Title`),
      this.read<{ OwningTeamId: number }>(this.url('SD Categories', '?$select=OwningTeamId&$top=100'))
    ]);
    const allCategoryTeamIds = Array.from(new Set(categories.map(c => c.OwningTeamId).filter(id => typeof id === 'number' && id > 0)));
    if (isAdmin) {
      const allTeams = Array.from(new Set([...allCategoryTeamIds, 13, 21, 36, 37, 38]));
      return { teams: allTeams, leadTeamIds: allTeams };
    }
    const membership = new Set(groups.map(g => g.Id));
    const engineeringGroup = groups.find(g => g.Title === 'SD Product Engineering');
    const teams = Array.from(new Set([
      ...categories.map(c => c.OwningTeamId).filter(id => membership.has(id)),
      ...(engineeringGroup ? [engineeringGroup.Id] : [])
    ]));
    const groupMap = new Map<number, string>(groups.map(g => [g.Id, g.Title]));
    const groupTitles = new Set(groups.map(g => g.Title));
    const leadTeamIds = teams.filter(teamId => {
      const teamTitle = groupMap.get(teamId);
      if (!teamTitle) return false;
      return groupTitles.has(`${teamTitle} Leads`) || groupTitles.has(`${teamTitle} Lead`);
    });
    return { teams, leadTeamIds };
  }
  public async getAgentTeams(): Promise<number[]> {
    return (await this.getQueueRoles()).teams;
  }
  public async getChangeRegister(): Promise<AgentTicket[]> {
    if (!await this.isAdminUser()) throw new Error('Governance access required.');
    const result: AgentTicket[] = [];
    let cursor = 0;
    for (;;) {
      const filter = "Id gt " + cursor + " and CategoryCode eq 'CHANGEREQUEST' and ProcessingComplete eq 1";
      const rows = await this.read<QueueItem>(this.url('SD Requests',
        `?$select=${queueSelect}&$expand=AssignedTo,Requester&$filter=${encodeURIComponent(filter)}&$orderby=Id asc&$top=200`), false, true);
      if (!rows.length) return result.reverse();
      const last = rows[rows.length - 1].Id;
      if (!(last > cursor)) throw new Error('Register pagination failed. Refresh to retry.');
      cursor = last;
      for (const row of rows) result.push(queueTicket(row, this.userId, true, []));
    }
  }

  public async getTeamRequests(ticketId?: number, newestFirst = true): Promise<AgentTicket[]> {
    if (ticketId !== undefined && (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647)) {
      throw new Error('Invalid request link.');
    }
    const isAdmin = await this.isAdminUser().catch(() => false);
    const { teams, leadTeamIds } = await this.getQueueRoles();
    if (!teams.length && !isAdmin) throw new Error('You are not a member of a configured support team.');
    const statusClause = isAdmin
      ? "(Status eq 'New' or Status eq 'Assigned' or Status eq 'In Progress' or Status eq 'Resolved' or Status eq 'Closed' or Status eq 'Pending Approval')"
      : "(Status eq 'New' or Status eq 'Assigned' or Status eq 'In Progress' or Status eq 'Resolved')";
    const teamClause = (teams.length > 0 && !isAdmin)
      ? ` and (${teams.map(t => `(OwningTeamId eq ${t} or EscalatedTeamId eq ${t})`).join(' or ')})`
      : '';
    const items = await this.read<QueueItem>(this.url('SD Requests', `?$select=${queueSelect}&$expand=AssignedTo,Requester&$filter=ProcessingComplete eq 1${ticketId === undefined ? '' : ` and Id eq ${ticketId}`}${teamClause} and ${statusClause}&$orderby=Created ${newestFirst ? 'desc' : 'asc'},Id ${newestFirst ? 'desc' : 'asc'}&$top=100`), false, true);
    return items.map(v => queueTicket(v, this.userId, isAdmin, leadTeamIds));
  }
  private validateOperation(operationId: string): void {
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(operationId)) throw new Error('Invalid operation ID. Refresh before trying again.');
  }
  public async getAssignment(operationId: string): Promise<AssignmentReceipt | undefined> {
    this.validateOperation(operationId);
    const rows = await this.read<{ Id: number; OperationId: string; ResultState?: string; ResultMessage?: string; ActionType?: string; TicketId?: number; TargetAgentId?: number; CabSchedulePayload?: string; __metadata?: { etag?: string } }>(this.url('SD Actions', `?$select=Id,OperationId,ResultState,ResultMessage,ActionType,TicketId,TargetAgentId,CabSchedulePayload&$filter=OperationId eq '${operationId}' and AuthorId eq ${this.userId}&$top=1`), false, true);
    const v = rows[0];
    const isHandoff = ['HandoffToProduct', 'ReturnFromProduct', 'HandoffToDba', 'ReturnFromDba'].indexOf(v?.ActionType || '') >= 0;
    const handoffRevision = /^"([0-9]+)"$/.exec(v?.__metadata?.etag || '');
    if (isHandoff && ['Applied', 'Rejected', 'Stale'].indexOf(v?.ResultState || '') >= 0 && (!handoffRevision || Number(handoffRevision[1]) <= 1)) {
      return { id: v.Id, operationId, state: 'Pending', message: 'Awaiting a confirmed result.' };
    }
    if (v?.ResultState === 'Applied') {
      // Initial action fields are caller-supplied. Confirm success against the protected register.
      const kind = v.ActionType || 'AssignSelf';
      let evidence: { Id: number }[] = [];
      if ((kind === 'AttachFile' || kind === 'AttachIntakeFile') && v.TicketId) {
        let reqId = v.TicketId;
        if (kind === 'AttachIntakeFile') {
          const reqs = await this.read<{ Id: number }>(this.url('SD Requests', `?$select=Id&$filter=SourceSubmissionId eq '${v.TicketId}' and RequesterId eq ${this.userId}&$top=1`), true);
          reqId = reqs[0]?.Id;
        }
        if (reqId) {
          const files = await this.read<{ FileName: string }>(this.url('SD Requests', `(${reqId})/AttachmentFiles?$select=FileName`));
          evidence = files.some(file => file.FileName.startsWith(`${operationId}_`)) ? [{ Id: v.Id }] : [];
        }
      } else if (kind === 'AssignSelf' || kind === 'AssignAgent' || kind === 'ReassignAgent') {
        const agentId = kind === 'AssignSelf' ? this.userId : v.TargetAgentId;
        if (Number.isInteger(v.TicketId) && (v.TicketId || 0) > 0 && Number.isInteger(agentId) && (agentId || 0) > 0) {
          const register = await this.read<{ Id: number; AssignmentOperationId?: string; AssignedToId?: number }>(
            this.url('SD Requests', `?$select=Id,AssignmentOperationId,AssignedToId&$filter=Id eq ${v.TicketId}&$top=1`), true);
          const assignment = register[0];
          if (assignment?.AssignmentOperationId === operationId && assignment.AssignedToId === agentId) {
            evidence = register;
          } else if (assignment?.AssignmentOperationId && assignment.AssignmentOperationId !== operationId) {
            return { id: v.Id, operationId, state: 'Stale', message: 'The ticket’s assignment has changed. Check the current owner in the queue.' };
          }
        } else if (kind === 'AssignSelf') {
          evidence = await this.read(this.url('SD Requests', `?$select=Id&$filter=AssignmentOperationId eq '${operationId}' and AssignedToId eq ${this.userId}&$top=1`));
        }
      } else if (kind === 'ReassessImpact') {
        evidence = await this.read(this.url('SD Requests', `?$select=Id&$filter=ImpactActionId eq ${v.Id}&$top=1`), true);
      } else if (kind === 'StartWork' || kind === 'Resolve') {
        const field = kind === 'StartWork' ? 'StartActionId' : 'ResolutionActionId';
        evidence = await this.read(this.url('SD Requests', `?$select=Id&$filter=${field} eq ${v.Id}&$top=1`), true);
      } else if (kind === 'ConfirmResolution' || kind === 'ReopenRequest') {
        evidence = await this.read(this.url('SD Requests', `?$select=Id&$filter=RequesterResponseActionId eq ${v.Id} and RequesterId eq ${this.userId}&$top=1`), true);
      } else if (['Approve', 'Reject', 'ApproveRequest', 'RejectRequest'].indexOf(kind) >= 0) {
        evidence = await this.read(this.url('SD Requests', `?$select=Id&$filter=ApprovalOperationId eq '${operationId}' and ApproverId eq ${this.userId}&$top=1`), true);
      } else if (kind === 'PublicComment' || kind === 'InternalNote') {
        evidence = await this.read(this.url(kind === 'InternalNote' ? 'SD Internal Notes' : 'SD Public Updates', `?$select=Id&$filter=SourceActionId eq ${v.Id} and ActorId eq ${this.userId} and IsReleased eq 1&$top=1`));
      } else if (kind === 'CancelTicket' && v.TicketId) {
        evidence = await this.read(this.url('SD Requests', `?$select=Id&$filter=Id eq ${v.TicketId} and RequesterId eq ${this.userId} and Status eq 'Closed' and ResolutionCode eq 'Cancelled'&$top=1`), true);
      } else if (kind === 'HandoffToProduct' || kind === 'ReturnFromProduct' || kind === 'HandoffToDba' || kind === 'ReturnFromDba') {
        // Ordinary callers can add, but cannot edit, their commands. A first-version
        // caller-supplied Applied value is not a worker-confirmed receipt.
        if (Number.isInteger(v.TicketId) && (v.TicketId || 0) > 0) {
          const tickets = await this.read<{ Id: number; ProcessingComplete: boolean; ProductHandoffState?: string; DbaHandoffState?: string; ProductAssigneeEmail?: string; ProductReleaseDisposition?: string }>(
            this.url('SD Requests', `?$select=Id,ProcessingComplete,ProductHandoffState,DbaHandoffState,ProductAssigneeEmail,ProductReleaseDisposition&$filter=Id eq ${v.TicketId}&$top=1`), true);
          const ticket = tickets[0];
          const targetEmail = (v.CabSchedulePayload || '').indexOf('@') >= 0 ? v.CabSchedulePayload : v.ResultMessage;
          const matches = ticket?.Id === v.TicketId && ticket?.ProcessingComplete === true && (
            (kind === 'HandoffToProduct' && ticket.ProductHandoffState === 'WithProduct' &&
              !!targetEmail && ticket.ProductAssigneeEmail?.toLowerCase() === targetEmail.toLowerCase()) ||
            (kind === 'ReturnFromProduct' && ticket.ProductHandoffState === 'Returned' &&
              ticket.ProductReleaseDisposition === (v.CabSchedulePayload === 'Hotfix' ? 'Hotfix' : 'ScheduledRelease')) ||
            (kind === 'HandoffToDba' && ticket.DbaHandoffState === 'WithDba') ||
            (kind === 'ReturnFromDba' && ticket.DbaHandoffState === 'Completed'));
          if (matches) evidence = tickets;
        }
      } else if (['VerifyRfc', 'ReturnRfc', 'ResubmitRfc'].indexOf(kind) >= 0 && v.TicketId) {
        const rows = await this.read<{ Id: number; RfcReview?: string }>(
          this.url('SD Requests', `?$select=Id,RfcReview&$filter=Id eq ${Number(v.TicketId)}&$top=1`));
        evidence = rows.filter(row => {
          const review = JSON.parse(row.RfcReview || '{}');
          return review.operation === operationId && review.state === kind;
        });
      } else if ((kind === 'RecordRfcPir' || kind === 'CorrectRfcReference') && v.TicketId) {
        const rows = await this.read<{ Id: number; ChangeRequestPayload?: string }>(
          this.url('SD Requests', `?$select=Id,ChangeRequestPayload&$filter=Id eq ${Number(v.TicketId)}&$top=1`), true, true);
        evidence = rows.filter(row => {
          const data = JSON.parse(row.ChangeRequestPayload || '{}');
          if (kind === 'RecordRfcPir') return data?.pir?.operation === operationId;
          return Array.isArray(data?.referenceHistory) &&
            data.referenceHistory.some((entry: { operation?: string }) => entry?.operation === operationId);
        });
      } else if (kind === 'RecordRfcEvidence' && v.TicketId) {
        const rows = await this.read<RawRfcEvidenceRow>(
          this.url('SD RFC Evidence', `?$select=Id,Title,EventKey,Created,EvidenceData&$filter=RequestKey eq '${Number(v.TicketId)}'&$top=5000`));
        evidence = rows.filter(row => {
          const parsed = parseEvidenceRow(row);
          return parsed?.operation === operationId;
        });
      } else if (kind === 'ScheduleCabMeeting' || kind === 'DispatchCabApprovals' || kind === 'ApproveAndRouteChange') {
        evidence = [{ Id: v.Id }];
      }
      if (!evidence.length) return { id: v.Id, operationId, state: 'Pending', message: 'Awaiting a confirmed result.' };
    }
    return v ? { id: v.Id, operationId: v.OperationId, state: v.ResultState || 'Pending', message: v.ResultMessage || 'Saved. Your action is awaiting validation.' } : undefined;
  }
  public async getAssignmentAgents(ticket: AgentTicket): Promise<AssignmentAgent[]> {
    if (!ticket.canAssignToAgent || !Number.isInteger(ticket.teamId) || ticket.teamId < 1) {
      throw new Error('The team lead role is required.');
    }
    const members = await this.read<{ Id: number; Title: string; Email: string; PrincipalType: number }>(
      `${this.siteUrl}/_api/web/sitegroups/getbyid(${ticket.teamId})/users?$select=Id,Title,Email,PrincipalType&$top=5000`);
    const reassignment = canReassignTicket(ticket);
    return members.filter(member => member.PrincipalType === 1 && member.Id !== ticket.requesterId &&
        (reassignment ? member.Id !== ticket.assignedToId : member.Id !== this.userId))
      .map(member => ({ id: member.Id, name: member.Title, email: member.Email }))
      .sort((left, right) => left.name.localeCompare(right.name) || left.id - right.id);
  }

  public async assignToSelf(ticket: AgentTicket, operationId: string): Promise<AssignmentReceipt> {
    return this.saveAssignment(ticket, operationId);
  }

  public async assignToAgent(ticket: AgentTicket, agentId: number, operationId: string): Promise<AssignmentReceipt> {
    if (!ticket.canAssignToAgent || !Number.isInteger(agentId) || agentId < 1 || agentId > 2147483647 ||
        agentId === ticket.requesterId || (canReassignTicket(ticket) ? agentId === ticket.assignedToId : agentId === this.userId)) {
      throw new Error('Choose another eligible agent from this team.');
    }
    return this.saveAssignment(ticket, operationId, agentId);
  }

  private async saveAssignment(ticket: AgentTicket, operationId: string, agentId?: number): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (ticket.isOwnRequest || ticket.requesterId === this.userId) throw new Error('Another agent must handle your own request.');
    const reassignment = agentId !== undefined && canReassignTicket(ticket);
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || (!reassignment && !isUnassignedTicket(ticket)) || !/^"[0-9]+"$/.test(ticket.version)) {
      throw new Error('This request changed. Refresh the queue before trying again.');
    }
    return this.saveAction(operationId, {
      Title: reassignment ? 'Reassign ticket' : agentId === undefined ? 'Assign to self' : 'Assign to agent',
      ActionType: reassignment ? 'ReassignAgent' : agentId === undefined ? 'AssignSelf' : 'AssignAgent',
      TicketId: String(ticket.id), ExpectedVersion: ticket.version,
      ...(agentId === undefined ? {} : { TargetAgentId: String(agentId) })
    });
  }

  public async getMessages(ticketId: number, internal: boolean): Promise<MessageEntry[]> {
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647) throw new Error('Invalid request reference.');
    const rows = await this.read<{ Id: number; SourceActionId: number; MessageText: string; Actor: { Title: string }; OccurredAt: string }>(this.url(internal ? 'SD Internal Notes' : 'SD Public Updates',
      `?$select=Id,SourceActionId,MessageText,Actor/Title,OccurredAt&$expand=Actor&$filter=TicketId eq ${ticketId} and IsReleased eq 1&$orderby=OccurredAt desc,Id desc&$top=100`), true);
    return rows.reverse().map(v => ({ id: v.Id, sourceActionId: v.SourceActionId, text: v.MessageText, actorName: v.Actor?.Title || 'Service desk', occurredAt: v.OccurredAt }));
  }
  public async postMessage(ticketId: number, internal: boolean, text: string, operationId: string): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647 || !text.trim() || text.length > 4000) throw new Error('Enter an update of 1–4,000 characters for a valid request.');
    return this.saveAction(operationId, {
      Title: internal ? 'Internal note' : 'Public update', ActionType: internal ? 'InternalNote' : 'PublicComment',
      TicketId: String(ticketId), ExpectedVersion: 'append', MessageText: text.trim()
    });
  }

  public async reassessImpact(ticket: AgentTicket, impact: Impact, reason: string, operationId: string): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || ticket.id > 2147483647 || ticket.isOwnRequest || ticket.assignedToId !== this.userId || ['Assigned', 'In Progress'].indexOf(ticket.status) < 0 || !/^"[0-9]+"$/.test(ticket.version)) {
      throw new Error('Only the assigned agent can reassess impact. Refresh the queue and review the request.');
    }
    if (['High', 'Medium', 'Low'].indexOf(impact) < 0 || impact === (ticket.assessedImpact || ticket.reportedImpact) || !reason.trim() || reason.length > 500) {
      throw new Error('Choose a different impact and enter a reason of 1–500 characters.');
    }
    return this.saveAction(operationId, {
      Title: 'Impact reassessment', ActionType: 'ReassessImpact', TicketId: String(ticket.id),
      ExpectedVersion: ticket.version, NewImpact: impact, MessageText: reason.trim()
    });
  }

  public async respondToResolution(ticket: RequestSummary, confirm: boolean, operationId: string, reason?: string): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!ticket.officialId || !Number.isInteger(ticket.officialId) || ticket.officialId < 1 || ticket.officialId > 2147483647 ||
        ticket.status !== 'Resolved' || !ticket.version || !/^"[0-9]+"$/.test(ticket.version)) {
      throw new Error('This request is unavailable for a response. Refresh My requests.');
    }
    const payload: Record<string, string> = {
      Title: confirm ? 'Confirm resolution' : 'Reopen request', ActionType: confirm ? 'ConfirmResolution' : 'ReopenRequest',
      TicketId: String(ticket.officialId), ExpectedVersion: ticket.version
    };
    if (reason && reason.trim()) {
      payload.MessageText = reason.trim();
    }
    return this.saveAction(operationId, payload);
  }

  public async startWork(ticket: AgentTicket, operationId: string): Promise<AssignmentReceipt> {
    this.validateLifecycle(ticket, 'Assigned', operationId);
    return this.saveAction(operationId, {
      Title: 'Start work', ActionType: 'StartWork', TicketId: String(ticket.id), ExpectedVersion: ticket.version
    });
  }

  public async resolve(ticket: AgentTicket, code: string, notes: string, operationId: string): Promise<AssignmentReceipt> {
    this.validateLifecycle(ticket, ['Assigned', 'In Progress'], operationId);
    if (!resolutionCodes.some(option => option.key === code) || !notes.trim() || notes.length > 4000) {
      throw new Error('Choose a resolution code and enter public notes of 1–4,000 characters.');
    }
    return this.saveAction(operationId, {
      Title: 'Resolve request', ActionType: 'Resolve', TicketId: String(ticket.id), ExpectedVersion: ticket.version,
      ResolutionCode: code, MessageText: notes.trim()
    });
  }

  public async submitApprovalDecision(
    ticketId: number,
    expectedVersion: string,
    decision: 'Approve' | 'Reject',
    notes: string,
    operationId: string
  ): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647 || !/^"[0-9]+"$/.test(expectedVersion)) {
      throw new Error('Invalid ticket or version. Refresh your approvals.');
    }
    const cleanNotes = notes ? notes.trim() : '';
    if (decision === 'Reject' && !cleanNotes) throw new Error('Enter a reason for rejecting the request.');
    if (cleanNotes.length > 4000) {
      throw new Error('Approval notes must not exceed 4,000 characters.');
    }
    return this.saveAction(operationId, {
      Title: `${decision} request`,
      ActionType: decision,
      TicketId: String(ticketId),
      ExpectedVersion: expectedVersion,
      MessageText: cleanNotes
    });
  }

  private validateLifecycle(ticket: AgentTicket, status: string | string[], operationId: string): void {
    this.validateOperation(operationId);
    const allowed = Array.isArray(status) ? status : [status];
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || ticket.id > 2147483647 || ticket.isOwnRequest || ticket.assignedToId !== this.userId || allowed.indexOf(ticket.status) < 0 || !/^"[0-9]+"$/.test(ticket.version)) {
      throw new Error('Only the assigned agent can perform this action at the current status. Refresh the queue.');
    }
  }

  private async saveAction(operationId: string, fields: Record<string, string>): Promise<AssignmentReceipt> {
    const existing = await this.getAssignment(operationId);
    if (existing) return existing;
    try {
      const response = await this.client.post(`${this.siteUrl}/_api/web/lists/getbytitle('SD Actions')/AddValidateUpdateItemUsingPath`, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'odata-version': '' },
        body: JSON.stringify({ listItemCreateInfo: { FolderPath: { DecodedUrl: `${this.siteUrl}/Lists/SDActions/User-${this.userId}` }, UnderlyingObjectType: 0 },
          formValues: [{ FieldName: 'OperationId', FieldValue: operationId }, ...Object.keys(fields).map(name => ({ FieldName: name, FieldValue: fields[name] }))],
          bNewDocumentUpdate: false })
      });
      await this.check(response);
      const result: { value: { HasException: boolean }[] } = await response.json();
      if (result.value.some(v => v.HasException)) throw new Error('Could not save this update. Keep this thread open and retry the same update.');
      const saved = await this.getAssignment(operationId);
      if (!saved) throw new Error('Save not confirmed. Keep this thread open and retry the same update.');
      return saved;
    } catch (error) {
      const recovered = await this.getAssignment(operationId).catch(() => undefined);
      if (recovered) return recovered;
      throw error;
    }
  }

  public async cancelTicket(
    ticket: { officialId?: number; version?: string; id?: number },
    reason: string,
    operationId: string
  ): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    const targetId = ticket.officialId || ticket.id;
    if (!targetId || !Number.isInteger(targetId) || targetId < 1) {
      throw new Error('Ticket is still processing intake or invalid.');
    }
    const cleanReason = reason ? reason.trim() : '';
    if (!cleanReason || cleanReason.length < 5) {
      throw new Error('Provide a reason of at least 5 characters for cancelling the request.');
    }
    if (cleanReason.length > 1000) {
      throw new Error('Cancellation reason must not exceed 1,000 characters.');
    }
    const version = ticket.version && /^"[0-9]+"$/.test(ticket.version) ? ticket.version : '"1"';
    return this.saveAction(operationId, {
      Title: 'Cancel request',
      ActionType: 'CancelTicket',
      TicketId: String(targetId),
      ExpectedVersion: version,
      MessageText: cleanReason
    });
  }

  private handoffVersion(ticket: AgentTicket): string {
    const version = ticket.version;
    if (!version || !/^"[1-9][0-9]*"$/.test(version)) {
      throw new Error('Refresh the queue to load the current ticket version before this handoff action.');
    }
    return version;
  }

  private handoffUpdateId(operationId: string, suffix: string): string {
    const candidate = operationId.slice(0, 32) + suffix;
    return candidate.toLowerCase() === operationId.toLowerCase() ? operationId.slice(0, 32) + 'f' + suffix.slice(1) : candidate;
  }

  private async saveHandoffUpdates(receipt: AssignmentReceipt, updates: Array<() => Promise<AssignmentReceipt>>): Promise<HandoffReceipt> {
    if (receipt.state !== 'Applied' && receipt.state !== 'Pending') return receipt;
    const results = await Promise.all(updates.map(async post => {
      try { return (await post()).state; }
      catch { return 'Failed'; }
    }));
    const state = results.every(result => result === 'Applied') ? 'Applied'
      : results.some(result => result !== 'Applied' && result !== 'Pending') ? 'Failed' : 'Pending';
    return { ...receipt, relatedUpdates: {
      state,
      message: state === 'Applied' ? 'Related updates are confirmed.'
        : state === 'Pending' ? 'Related handoff details are still processing; check again to confirm them.'
          : 'A related handoff update could not be confirmed. Check again or contact the service desk for review.'
    } };
  }

  public async handoffToProduct(
    ticket: AgentTicket,
    assignee: DirectoryUser,
    notes: string,
    operationId: string
  ): Promise<HandoffReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || ticket.id > 2147483647) {
      throw new Error('Invalid request reference.');
    }
    if (ticket.categoryCode !== 'APPSUPPORT') {
      throw new Error('Product handoff is only available for Application Support requests.');
    }
    const targetEmail = assignee ? (assignee.email || assignee.key || '') : '';
    if (!targetEmail) {
      throw new Error('Choose an eligible product assignee with a valid email address.');
    }
    const cleanNotes = (notes || '').trim().slice(0, 4000);
    if (!cleanNotes || cleanNotes.length < 5) {
      throw new Error('Please provide technical handoff notes and reproduction details (min 5 characters).');
    }
    const version = this.handoffVersion(ticket);
    const targetName = assignee.name || targetEmail;

    const receipt = await this.saveAction(operationId, {
      Title: `Handoff to Product: ${targetName}`,
      ActionType: 'HandoffToProduct',
      TicketId: String(ticket.id),
      ExpectedVersion: version,
      ResultMessage: targetEmail,
      CabSchedulePayload: targetEmail,
      MessageText: cleanNotes
    });

    const noteGuid = this.handoffUpdateId(operationId, '0001');
    const pubGuid = this.handoffUpdateId(operationId, '0002');
    return this.saveHandoffUpdates(receipt, [
      () => this.postMessage(ticket.id, true, `[Product Handoff Requested -> ${targetName} (${targetEmail})]: ${cleanNotes}`, noteGuid),
      () => this.postMessage(ticket.id, false, `A handoff to the Product Engineering team (${targetName}) has been requested for technical investigation. Confirmation is pending.`, pubGuid)
    ]);
  }

  public async returnFromProduct(
    ticket: AgentTicket,
    findings: string,
    operationId: string,
    releaseDisposition?: ProductReleaseDisposition
  ): Promise<HandoffReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || ticket.id > 2147483647) {
      throw new Error('Invalid request reference.');
    }
    if (ticket.categoryCode !== 'APPSUPPORT') {
      throw new Error('Product handoff is only available for Application Support requests.');
    }
    const cleanFindings = (findings || '').trim().slice(0, 4000);
    if (!cleanFindings || cleanFindings.length < 5) {
      throw new Error('Please provide product investigation findings and technical resolution details (min 5 characters).');
    }
    const version = this.handoffVersion(ticket);
    const disposition: ProductReleaseDisposition = releaseDisposition === 'ScheduledRelease' ? 'ScheduledRelease' : 'Hotfix';

    const receipt = await this.saveAction(operationId, {
      Title: 'Product Findings Returned',
      ActionType: 'ReturnFromProduct',
      TicketId: String(ticket.id),
      ExpectedVersion: version,
      CabSchedulePayload: disposition,
      MessageText: cleanFindings
    });

    const noteGuid = this.handoffUpdateId(operationId, '0003');
    return this.saveHandoffUpdates(receipt, [() => this.postMessage(ticket.id, true, `[Product Findings Submitted]: ${cleanFindings}\n[Disposition: ${disposition}]`, noteGuid)]);
  }

  public async handoffToDba(
    ticket: AgentTicket,
    scriptNotes: string,
    operationId: string
  ): Promise<HandoffReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || ticket.id > 2147483647) {
      throw new Error('Invalid request reference.');
    }
    const cleanNotes = (scriptNotes || '').trim().slice(0, 4000);
    if (!cleanNotes || cleanNotes.length < 5) {
      throw new Error('Please provide SQL script execution details and rollback verification notes (min 5 characters).');
    }
    const version = this.handoffVersion(ticket);

    const receipt = await this.saveAction(operationId, {
      Title: 'Handoff to DBA: SQL Execution',
      ActionType: 'HandoffToDba',
      TicketId: String(ticket.id),
      ExpectedVersion: version,
      MessageText: cleanNotes
    });

    const noteGuid = this.handoffUpdateId(operationId, '0004');
    return this.saveHandoffUpdates(receipt, [() => this.postMessage(ticket.id, true, `[DBA SQL Handoff Requested]: ${cleanNotes}`, noteGuid)]);
  }

  public async returnFromDba(
    ticket: AgentTicket,
    executionNotes: string,
    operationId: string
  ): Promise<HandoffReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticket.id) || ticket.id < 1 || ticket.id > 2147483647) {
      throw new Error('Invalid request reference.');
    }
    const cleanNotes = (executionNotes || '').trim().slice(0, 4000);
    if (!cleanNotes || cleanNotes.length < 5) {
      throw new Error('Please provide DBA execution outcome and verification evidence (min 5 characters).');
    }
    const version = this.handoffVersion(ticket);

    const receipt = await this.saveAction(operationId, {
      Title: 'DBA Execution Completed',
      ActionType: 'ReturnFromDba',
      TicketId: String(ticket.id),
      ExpectedVersion: version,
      MessageText: cleanNotes
    });

    const noteGuid = this.handoffUpdateId(operationId, '0005');
    return this.saveHandoffUpdates(receipt, [() => this.postMessage(ticket.id, true, `[DBA Execution Outcome Submitted]: ${cleanNotes}`, noteGuid)]);
  }

  public async exportControlledAuditArchive(): Promise<{ filename: string; bytes: Uint8Array; summary: ControlledAuditSummary }> {
    const isAdmin = await this.isAdminUser().catch(() => false);
    if (!isAdmin) {
      throw new Error('Controlled audit export requires Governance or Site Administrator access.');
    }

    const collection = await new SharePointAuditCollection(this.client, this.siteUrl, this.userId).collect();
    return buildControlledAuditArchive({
      exportedBy: this.userEmail || `User-${this.userId}`,
      siteUrl: this.siteUrl,
      ...collection
    });
  }

  public async isAdminUser(): Promise<boolean> {
    try {
      const users = await this.read<{ Id: number; IsSiteAdmin?: boolean; Email?: string; Title?: string }>(
        `${this.siteUrl}/_api/web/siteusers?$filter=Id eq ${this.userId}&$select=Id,IsSiteAdmin,Email,Title`,
        true
      );
      if (users.length > 0 && users[0].IsSiteAdmin) return true;
    } catch {
      // Non-site-administrators may not have permission to enumerate siteusers; fall through to currentuser/groups.
    }
    try {
      const groups = await this.read<{ Id: number; Title: string }>(
        `${this.siteUrl}/_api/web/currentuser/groups?$select=Id,Title`,
        true
      );
      return groups.some(g => g.Title === 'SD Governance and Administration' || g.Title === 'SD Governance and Administration Leads');
    } catch {
      return false;
    }
  }

  public async getAdminDiagnostics(): Promise<AdminDiagnosticData> {
    const isAdmin = await this.isAdminUser().catch(() => false);
    const users = await this.read<{ Id: number; IsSiteAdmin?: boolean; Email?: string; Title?: string }>(
      `${this.siteUrl}/_api/web/siteusers?$filter=Id eq ${this.userId}&$select=Id,IsSiteAdmin,Email,Title`,
      true
    ).catch(() => []);
    const currentUser = users[0] ? {
      id: users[0].Id,
      title: users[0].Title || '',
      email: users[0].Email || '',
      isSiteAdmin: !!users[0].IsSiteAdmin
    } : { id: this.userId, title: 'Current User', email: '', isSiteAdmin: false };

    const [categoriesRaw, attachmentPolicy, processingRaw, actionsRaw, groupsRaw] = await Promise.all([
      this.read<{ CategoryCode?: string; Code?: string; Title: string; OwningTeamId: number; RequiresApproval?: boolean }>(
        this.url('SD Categories', '?$select=CategoryCode,Title,OwningTeamId,RequiresApproval&$top=100'),
        true
      ).catch(() => []),
      this.getAttachmentPolicy().catch(() => undefined),
      this.read<{ LastSubmissionId?: number; LastActionId?: number; Enabled?: boolean; SharedMailbox?: string }>(
        this.url('SD Processing', '?$select=LastSubmissionId,LastActionId,Enabled,SharedMailbox&$top=1'),
        true
      ).catch(() => []),
      this.read<{
        Id: number;
        ActionType?: string;
        ResultState?: string;
        ResultMessage?: string;
        TicketId?: number;
        Created: string;
        OperationId?: string;
        ResolutionCode?: string;
        NewImpact?: string;
        Author?: { Title?: string; EMail?: string };
      }>(
        this.url('SD Actions', '?$select=Id,ActionType,ResultState,ResultMessage,TicketId,Created,OperationId,ResolutionCode,NewImpact,Author/Title,Author/EMail&$expand=Author&$orderby=Id desc&$top=100'),
        true
      ).catch(() => []),
      this.read<{ Id: number; Title: string }>(
        `${this.siteUrl}/_api/web/sitegroups?$select=Id,Title`,
        true
      ).catch(() => [])
    ]);

    const teamTitleMap = new Map<number, string>(groupsRaw.map(g => [g.Id, g.Title]));
    const categories = categoriesRaw.map(c => ({
      code: c.CategoryCode || c.Code || '',
      title: c.Title,
      owningTeamId: c.OwningTeamId,
      owningTeamTitle: teamTitleMap.get(c.OwningTeamId) || (c.OwningTeamId === 21 ? 'SD Application Support' : (c.OwningTeamId === 13 ? 'IT Support Desk' : `Team ${c.OwningTeamId}`)),
      requiresApproval: !!c.RequiresApproval
    }));

    const processing = processingRaw[0];
    const processingState = processing ? {
      lastSubmissionId: processing.LastSubmissionId ?? 0,
      lastActionId: processing.LastActionId ?? 0,
      enabled: processing.Enabled !== false,
      sharedMailbox: processing.SharedMailbox || 'operator@example.com'
    } : undefined;

    const recentActions: AuditActionRecord[] = actionsRaw
      .filter(a => !!a.ActionType)
      .map(a => ({
        id: a.Id,
        actionType: a.ActionType || 'Unknown',
        resultState: a.ResultState || 'Pending',
        resultMessage: a.ResultMessage || undefined,
        ticketId: a.TicketId,
        created: a.Created,
        operationId: a.OperationId || '',
        actorName: a.Author?.Title,
        actorEmail: a.Author?.EMail,
        resolutionCode: a.ResolutionCode || undefined,
        newImpact: a.NewImpact || undefined
      }));

    return {
      isAdmin,
      currentUser,
      categories,
      attachmentPolicy,
      processingState,
      recentActions
    };
  }

  public async getOperationsMetrics(): Promise<OperationsMetrics> {
    const items = await this.read<{
      Id: number;
      Status: string;
      Priority: string;
      OwningTeamId: number;
      AssignedToId?: number;
      Created: string;
      ResolvedAt?: string;
      ClosedAt?: string;
    }>(
      this.url('SD Requests', '?$select=Id,Status,Priority,OwningTeamId,AssignedToId,Created,ResolvedAt,ClosedAt&$filter=ProcessingComplete eq 1&$top=1000'),
      true
    ).catch(() => []);

    const now = Date.now();
    let openCount = 0;
    let newCount = 0;
    let assignedCount = 0;
    let inProgressCount = 0;
    let pendingApprovalCount = 0;
    let resolvedCount = 0;
    let closedCount = 0;
    let p1CriticalCount = 0;
    let p2HighCount = 0;
    let p3StandardCount = 0;
    let unassignedCount = 0;
    let itSupportCount = 0;
    let appSupportCount = 0;
    let slaBreachRiskCount = 0;
    const teamCounts: { [teamId: number]: number } = {};

    for (const item of items) {
      const status = item.Status;
      const isOpen = status === 'New' || status === 'Assigned' || status === 'In Progress' || status === 'Pending Approval';
      if (isOpen) openCount++;

      if (status === 'New') newCount++;
      else if (status === 'Assigned') assignedCount++;
      else if (status === 'In Progress') inProgressCount++;
      else if (status === 'Pending Approval') pendingApprovalCount++;
      else if (status === 'Resolved') resolvedCount++;
      else if (status === 'Closed') closedCount++;

      if (isOpen) {
        if (item.Priority === 'P1') p1CriticalCount++;
        else if (item.Priority === 'P2') p2HighCount++;
        else if (item.Priority === 'P3') p3StandardCount++;

        if (!item.AssignedToId) unassignedCount++;

        const ageHours = (now - new Date(item.Created).getTime()) / (1000 * 60 * 60);
        if (item.Priority === 'P1' && ageHours > 2) slaBreachRiskCount++;
        else if (item.Priority === 'P2' && ageHours > 4) slaBreachRiskCount++;
        else if (item.Priority === 'P3' && ageHours > 16) slaBreachRiskCount++;
      }

      if (item.OwningTeamId) {
        teamCounts[item.OwningTeamId] = (teamCounts[item.OwningTeamId] || 0) + 1;
      }
      if (item.OwningTeamId === 13) itSupportCount++;
      else if (item.OwningTeamId === 21) appSupportCount++;
    }

    return {
      totalTickets: items.length,
      openCount,
      newCount,
      assignedCount,
      inProgressCount,
      pendingApprovalCount,
      resolvedCount,
      closedCount,
      p1CriticalCount,
      p2HighCount,
      p3StandardCount,
      unassignedCount,
      itSupportCount,
      appSupportCount,
      teamBreakdown: teamCounts,
      slaBreachRiskCount
    };
  }

  public async getOperationsCalendar(): Promise<OperationsCalendarData> {
    const rows = await this.read<{
      Id: number;
      Title: string;
      ClosureEnabled?: boolean;
      WorkingDays?: string;
      ResponseDays?: number;
      PilotTicketId?: number;
    }>(
      this.url('SD Calendar', '?$select=Id,Title,ClosureEnabled,WorkingDays,ResponseDays,PilotTicketId&$top=20'),
      true
    ).catch(() => []);

    const policyRow = rows.find(r => r.Title === 'Resolution response' || r.ClosureEnabled !== undefined) || rows[0];

    const defaultHolidays = [
      'New Year’s Day (1 Jan)',
      'Good Friday',
      'Easter Monday',
      'Workers’ Day (1 May)',
      'Democracy Day (12 Jun)',
      'Eid al-Fitr & Eid al-Adha',
      'Independence Day (1 Oct)',
      'Christmas Day (25 Dec)',
      'Boxing Day (26 Dec)'
    ];

    const policy: OperatingCalendarPolicy = {
      closureEnabled: policyRow?.ClosureEnabled === true,
      workingDays: policyRow?.WorkingDays || '1,2,3,4,5 (Monday - Friday)',
      responseDays: policyRow?.ResponseDays || 5,
      operatingHours: 'Africa/Lagos (UTC+1) 08:00 - 17:00 WAT',
      holidays: defaultHolidays
    };

    const events: MaintenanceWindow[] = [
      {
        id: 101,
        title: 'End-of-Day Core Settlement Window',
        category: 'Freeze',
        status: 'Active',
        startDateTime: 'Daily 23:00 WAT',
        endDateTime: 'Daily 01:30 WAT',
        affectedSystems: 'ExampleOrg Core Banking, Settlement API, Clearing House Integration',
        description: 'Scheduled settlement run. Payment recon queues operate in non-blocking deferred posting mode.'
      },
      {
        id: 102,
        title: 'Microsoft 365 Tenant Security & Exchange Cumulative Patching',
        category: 'Maintenance',
        status: 'Scheduled',
        startDateTime: 'Saturday 02:00 WAT',
        endDateTime: 'Saturday 05:00 WAT',
        affectedSystems: 'Exchange Online, Teams Auth, Conditional Access Policies',
        description: 'Routine Microsoft 365 security token refresh and access rule synchronization.'
      },
      {
        id: 103,
        title: 'POS Terminal Gateway & Switch Cluster Optimization',
        category: 'Deployment',
        status: 'Scheduled',
        startDateTime: 'Sunday 01:00 WAT',
        endDateTime: 'Sunday 03:00 WAT',
        affectedSystems: 'Terminal Management System (TMS), Merchant Switch',
        description: 'Firmware profile updates for POS devices and switch node latency balancing.'
      }
    ];

    return { policy, events };
  }

  public async searchUsers(query: string): Promise<DirectoryUser[]> {
    const clean = (query || '').trim().slice(0, 100);
    if (clean.length < 2) return [];

    const cacheKey = clean.toLowerCase();
    const cached = this.searchUsersCache.get(cacheKey);
    if (cached && Date.now() - cached.timestamp < 5 * 60 * 1000) {
      return cached.users;
    }

    const url = `${this.siteUrl}/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.ClientPeoplePickerSearchUser`;
    const payload = JSON.stringify({
      queryParams: {
        QueryString: clean,
        MaximumEntitySuggestions: 7,
        AllowEmailAddresses: true,
        AllowMultipleEntities: false,
        AllUrlZones: false,
        PrincipalType: 1,
        PrincipalSource: 15
      }
    });

    try {
      const response = await this.client.post(url, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/json;charset=utf-8'
        },
        body: payload
      });

      if (!response.ok) return [];

      const data = await response.json();
      const raw = data.value || data.d?.ClientPeoplePickerSearchUser;
      if (!raw) return [];

      const entities: Array<{
        Key?: string;
        DisplayText?: string;
        Description?: string;
        EntityType?: string;
        EntityData?: {
          Email?: string;
          Title?: string;
          Department?: string;
        };
      }> = typeof raw === 'string' ? JSON.parse(raw) : raw;

      if (!Array.isArray(entities)) return [];

      const users: DirectoryUser[] = [];
      const seen = new Set<string>();

      for (const e of entities) {
        let email = (e.EntityData?.Email || e.Description || '').trim().toLowerCase();
        if (!email || !email.includes('@')) {
          const key = e.Key || '';
          if (key.includes('|')) {
            const candidate = key.split('|').pop()?.trim().toLowerCase() || '';
            if (candidate.includes('@')) email = candidate;
          }
        }
        if (!email || !email.includes('@') || seen.has(email)) continue;
        seen.add(email);

        users.push({
          key: e.Key || email,
          name: (e.DisplayText || email).trim(),
          email,
          title: e.EntityData?.Title?.trim() || undefined,
          department: e.EntityData?.Department?.trim() || undefined
        });
      }

      this.searchUsersCache.set(cacheKey, { timestamp: Date.now(), users });
      return users;
    } catch {
      return [];
    }
  }

  public async getRfcSubsidiaries(): Promise<{ key: string; text: string }[]> {
    const rows = await this.read<{ Title: string; EntityCode: string }>(
      this.url('SD Subsidiaries', '?$select=Title,EntityCode&$filter=Enabled eq 1&$orderby=Title&$top=500'));
    return rows.map(row => ({ key: row.EntityCode, text: row.Title + ' (' + row.EntityCode + ')' }));
  }

  public async getQueueDirectories(): Promise<QueueDirectoryEntry[]> {
    const groups = await this.read<{ Id: number; Title: string }>(
      `${this.siteUrl}/_api/web/sitegroups?$select=Id,Title&$top=200`,
      true
    ).catch(() => []);
    const titleToCode: Record<string, string> = {
      'SD Cloud Infrastructure': 'CLOUDINFRA',
      'SD DevOps & Platform Engineering': 'DEVOPS',
      'SD DevSecOps & Information Security': 'DEVSECOPS',
      'SD Database Administration': 'DBA',
      'SD Application Support': 'APP',
      'SD Pilot Support': 'IT',
      'SD Governance and Administration': 'CHANGEGOV',
      'SD Product Engineering': 'ENGINEERING'
    };
    const results: QueueDirectoryEntry[] = [];
    for (const g of groups) {
      const code = titleToCode[g.Title];
      if (code) {
        results.push({ id: g.Id, title: g.Title, code });
      }
    }
    if (results.length > 0) return results;
    const categories = await this.read<{ OwningTeamId?: number; OwningTeam?: { Title?: string } }>(
      this.url('SD Categories', '?$select=OwningTeamId,OwningTeam/Title&$expand=OwningTeam&$top=200'),
      true
    ).catch(() => []);
    const seen = new Set<number>();
    for (const cat of categories) {
      const id = Number(cat.OwningTeamId || 0);
      const title = cat.OwningTeam?.Title || '';
      const code = titleToCode[title];
      if (id > 0 && code && !seen.has(id)) {
        seen.add(id);
        results.push({ id, title, code });
      }
    }
    return results;
  }

  public async getQueueMembers(teamId: number): Promise<AssignmentAgent[]> {
    if (!Number.isInteger(teamId) || teamId < 1) return [];
    const members = await this.read<{ Id: number; Title: string; Email: string; PrincipalType: number }>(
      `${this.siteUrl}/_api/web/sitegroups/getbyid(${teamId})/users?$select=Id,Title,Email,PrincipalType&$top=5000`,
      true
    ).catch(() => []);
    return members
      .filter(member => member.PrincipalType === 1 && !!member.Email)
      .map(member => ({ id: member.Id, name: member.Title, email: member.Email }))
      .sort((left, right) => left.name.localeCompare(right.name) || left.id - right.id);
  }

  public async reviewRfc(ticketId: number, version: string, action: 'VerifyRfc' | 'ReturnRfc' | 'ResubmitRfc' | 'RecordRfcPir' | 'CorrectRfcReference',
    message: string, operationId: string): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || !/^"[0-9]+"$/.test(version)) {
      throw new Error('Refresh the change request before reviewing it.');
    }
    return this.saveAction(operationId, {
      Title: 'RFC completeness review', ActionType: action, TicketId: String(ticketId),
      ExpectedVersion: version, MessageText: message
    });
  }

  public async getRfcEvidence(ticketId: number): Promise<RfcEvidenceEntry[]> {
    if (!Number.isInteger(ticketId) || ticketId < 1) return [];
    const rows = await this.read<RawRfcEvidenceRow>(
      this.url('SD RFC Evidence', `?$select=Id,Title,EventKey,Created,EvidenceData&$filter=RequestKey eq '${ticketId}'&$orderby=Id asc&$top=5000`)
    );
    return rows.map(parseEvidenceRow).filter((r): r is RfcEvidenceEntry => Boolean(r));
  }

  public async recordRfcEvidence(ticketId: number, version: string, message: string, operationId: string): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || !/^"[0-9]+"$/.test(version)) {
      throw new Error('Refresh the change request before recording evidence.');
    }
    return this.saveAction(operationId, {
      Title: 'RFC governance evidence', ActionType: 'RecordRfcEvidence', TicketId: String(ticketId),
      ExpectedVersion: version, MessageText: message
    });
  }

  public async scheduleCabMeeting(
    ticketId: number,
    expectedVersion: string,
    schedule: CabMeetingScheduleInput,
    operationId: string
  ): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647 || !/^"[0-9]+"$/.test(expectedVersion)) {
      throw new Error('Invalid ticket or version. Refresh before scheduling a CAB meeting.');
    }
    if (!schedule.scheduledStartIso || !schedule.scheduledEndIso || !schedule.attendeeEmails.length) {
      throw new Error('Select a CAB meeting date/time and at least one attendee.');
    }
    return this.saveAction(operationId, {
      Title: 'Schedule CAB Teams meeting',
      ActionType: 'ScheduleCabMeeting',
      TicketId: String(ticketId),
      ExpectedVersion: expectedVersion,
      MessageText: schedule.agendaNotes?.trim() || 'CAB deliberation meeting scheduled.',
      CabSchedulePayload: JSON.stringify({
        scheduledStartIso: schedule.scheduledStartIso,
        scheduledEndIso: schedule.scheduledEndIso,
        durationMinutes: schedule.durationMinutes,
        attendeeEmails: schedule.attendeeEmails,
        updatedPayloadJson: schedule.updatedPayloadJson
      })
    });
  }

  public async dispatchCabApprovals(
    ticketId: number,
    expectedVersion: string,
    approvers: { roleTitle: string; approverName: string; approverEmail: string }[],
    updatedPayloadJson: string,
    notes: string,
    operationId: string
  ): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647 || !/^"[0-9]+"$/.test(expectedVersion)) {
      throw new Error('Invalid ticket or version. Refresh before dispatching CAB approvals.');
    }
    if (!approvers.length) {
      throw new Error('Select at least one CAB / executive approver.');
    }
    return this.saveAction(operationId, {
      Title: 'Dispatch CAB executive approvals',
      ActionType: 'DispatchCabApprovals',
      TicketId: String(ticketId),
      ExpectedVersion: expectedVersion,
      MessageText: notes?.trim() || 'Change Request verified complete by Compliance and dispatched for CAB approval.',
      CabSchedulePayload: JSON.stringify({ approvers, updatedPayloadJson })
    });
  }

  public async approveAndRouteChange(
    ticketId: number,
    expectedVersion: string,
    targetTeamId: number,
    targetAgentId: number | undefined,
    updatedPayloadJson: string,
    notes: string,
    operationId: string
  ): Promise<AssignmentReceipt> {
    this.validateOperation(operationId);
    if (!Number.isInteger(ticketId) || ticketId < 1 || ticketId > 2147483647 || !/^"[0-9]+"$/.test(expectedVersion)) {
      throw new Error('Invalid ticket or version. Refresh before routing this change.');
    }
    if (!Number.isInteger(targetTeamId) || targetTeamId < 1) {
      throw new Error('Select the target execution queue (Cloud Infrastructure, DevOps, DevSecOps, DBA, or Application Support).');
    }
    const fields: Record<string, string> = {
      Title: 'Approve and route change request',
      ActionType: 'ApproveAndRouteChange',
      TicketId: String(ticketId),
      ExpectedVersion: expectedVersion,
      TargetTeamId: String(targetTeamId),
      MessageText: notes?.trim() || 'Approved by Change Governance and routed to technical execution queue.',
      CabSchedulePayload: updatedPayloadJson
    };
    if (targetAgentId && Number.isInteger(targetAgentId) && targetAgentId > 0) {
      fields.TargetAgentId = String(targetAgentId);
    }
    return this.saveAction(operationId, fields);
  }
}
