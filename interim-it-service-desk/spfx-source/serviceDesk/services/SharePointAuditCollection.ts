import { SPHttpClient } from '@microsoft/sp-http';
import { AuditCollectionEvidence, AuditMessageRecord, ControlledAuditArchiveInput } from '../domain/auditExport';
import { QueueItem, RawPendingApproval, approvalOverview, approvalSelect, queueSelect, queueTicket } from './requestRecords';

// Browser safety limits reject the whole export rather than quietly truncating it.
export const auditPageLimit = 1000;
export const auditRowLimit = 100000;
interface FileRecord { FileName: string; ServerRelativeUrl: string; }
type AuditRequest = QueueItem & RawPendingApproval & {
  ProcessingComplete: boolean; RequiresApproval?: boolean; ApprovedAt?: string; ApproverId?: number;
  Approver?: { Title?: string; EMail?: string }; NativeApprovalId?: string; NativeApprovalState?: string;
  AttachmentFiles: FileRecord[] | { results: FileRecord[]; __next?: string };
};
interface ActionRecord {
  Id: number; ActionType?: string; ResultState?: string; ResultMessage?: string;
  TicketId?: number; Created: string; OperationId?: string; ResolutionCode?: string; NewImpact?: string;
  Author?: { Title?: string; EMail?: string };
}
interface MessageRecord {
  Id: number; TicketId: number; SourceActionId?: number; MessageText?: string; OccurredAt?: string;
  Actor?: { Title?: string; EMail?: string };
}
type Collection = Omit<ControlledAuditArchiveInput, 'exportedBy' | 'siteUrl'>;

/** Export-only adapter. Caller verifies the admin role; SharePoint enforces every read. */
export class SharePointAuditCollection {
  public constructor(private readonly client: SPHttpClient, private readonly siteUrl: string, private readonly userId: number) {}

  private async rows<T extends { Id: number }>(list: string, query: string, scope: string): Promise<{ rows: T[]; evidence: AuditCollectionEvidence['sources'][number] }> {
    const initial = new URL(`${this.siteUrl}/_api/web/lists/getbytitle('${list}')/items?${query}&$orderby=Id asc&$top=2000`);
    const seen = new Set<string>();
    const ids = new Set<number>();
    const rows: T[] = [];
    const pending: URL[] = [initial];
    while (pending.length) {
      const current = pending.pop() as URL;
      // Restrict continuation to the same list and query scope, including select/filter.
      if (current.origin !== initial.origin || current.pathname !== initial.pathname || current.hash || current.username || current.password) {
        throw new Error(`Controlled audit export stopped: unexpected ${list} page location.`);
      }
      initial.searchParams.forEach((value, key) => {
        if (current.searchParams.getAll(key).length !== 1 || current.searchParams.get(key) !== value) {
          throw new Error(`Controlled audit export stopped: changed ${list} page scope.`);
        }
      });
      current.searchParams.forEach((_value, key) => {
        if (!initial.searchParams.has(key) && key !== '$skiptoken' && key !== '$skip') {
          throw new Error(`Controlled audit export stopped: unexpected ${list} page query.`);
        }
      });
      current.searchParams.sort();
      if (seen.has(current.href) || seen.size >= auditPageLimit) {
        throw new Error(`Controlled audit export stopped: repeated page or page limit for ${list}.`);
      }
      seen.add(current.href);
      let body: { value?: T[]; 'odata.nextLink'?: unknown; '@odata.nextLink'?: unknown; d?: { results?: T[]; __next?: unknown } };
      try {
        const response = await this.client.get(current.href, SPHttpClient.configurations.v1, {
          headers: { Accept: 'application/json;odata=verbose', 'odata-version': '' }
        });
        if (!response.ok) throw new Error('Read failed');
        body = await response.json();
      } catch {
        throw new Error(`Controlled audit export could not read ${list}. Check access and availability, then retry; no archive was created.`);
      }
      const page = body?.value || body?.d?.results;
      if (!Array.isArray(page)) throw new Error(`Controlled audit export stopped: invalid ${list} response.`);
      for (const row of page) {
        if (!row || !Number.isInteger(row.Id) || row.Id < 1 || ids.has(row.Id)) {
          throw new Error(`Controlled audit export stopped: invalid or repeated ${list} record. Retry the collection.`);
        }
        ids.add(row.Id);
        if (ids.size > auditRowLimit) throw new Error(`Controlled audit export stopped: ${list} exceeds the browser row limit.`);
        rows.push(row);
      }
      const links = [body['odata.nextLink'], body['@odata.nextLink'], body.d?.__next].filter(value => value !== undefined && value !== null);
      if (links.some(link => typeof link !== 'string' || !link.trim()) || new Set(links).size > 1) {
        throw new Error(`Controlled audit export stopped: invalid ${list} continuation.`);
      }
      try {
        if (links.length) pending.push(new URL(links[0] as string, current.href));
      } catch {
        throw new Error(`Controlled audit export stopped: invalid ${list} continuation.`);
      }
    }
    return { rows, evidence: { list, scope, pages: seen.size, rows: rows.length } };
  }

  public async collect(): Promise<Collection> {
    const startedAtUtc = new Date().toISOString();
    const fields = Array.from(new Set((queueSelect + ',' + approvalSelect + ',ProcessingComplete,RequiresApproval,ApprovedAt,ApproverId,Approver/Title,Approver/EMail,NativeApprovalId,NativeApprovalState,ClosedAt,AutoClosed,ReopenCount,AttachmentFiles/FileName,AttachmentFiles/ServerRelativeUrl').split(','))).join(',');
    const requests = await this.rows<AuditRequest>('SD Requests', `$select=${fields}&$expand=AssignedTo,Requester,Approver,AttachmentFiles&$filter=ProcessingComplete eq 1`, 'All processed requests, every status; current approval fields and attachment metadata');
    const actions = await this.rows<ActionRecord>('SD Actions', '$select=Id,ActionType,ResultState,ResultMessage,TicketId,Created,OperationId,ResolutionCode,NewImpact,Author/Title,Author/EMail&$expand=Author', 'All action records, every result state');
    const messageQuery = '$select=Id,TicketId,SourceActionId,MessageText,OccurredAt,Actor/Title,Actor/EMail&$expand=Actor&$filter=IsReleased eq 1';
    const publicRows = await this.rows<MessageRecord>('SD Public Updates', messageQuery, 'Released public updates');
    const internalRows = await this.rows<MessageRecord>('SD Internal Notes', messageQuery, 'Released internal notes');
    const message = (m: MessageRecord): AuditMessageRecord => ({
      id: m.Id, ticketId: m.TicketId, sourceActionId: m.SourceActionId,
      actorName: m.Actor?.Title, actorEmail: m.Actor?.EMail,
      occurredAt: m.OccurredAt || '', messageText: m.MessageText || ''
    });
    const now = Date.now();
    const attachments: ControlledAuditArchiveInput['attachments'] = [];
    for (const row of requests.rows) {
      const expanded = row.AttachmentFiles;
      const files = Array.isArray(expanded) ? expanded : expanded?.results;
      if (!Array.isArray(files) || (!Array.isArray(expanded) && expanded.__next) ||
          Object.keys(expanded).some(key => /nextlink|__deferred/i.test(key))) {
        throw new Error('Controlled audit export stopped: incomplete attachment metadata. Retry the collection.');
      }
      for (const file of files) {
        if (!file || typeof file.FileName !== 'string' || typeof file.ServerRelativeUrl !== 'string') {
          throw new Error('Controlled audit export stopped: invalid attachment metadata.');
        }
        attachments.push({ ticketId: row.Id, ticketNumber: row.TicketNumber || `ITSR-${row.Id}`, fileName: file.FileName, serverRelativeUrl: file.ServerRelativeUrl });
      }
    }
    return {
      requests: requests.rows.map(row => ({ ...queueTicket(row, this.userId, true, []),
        requesterName: row.Requester?.Title, requesterEmail: row.Requester?.EMail, managerEmail: row.ManagerEmail,
        closedAt: row.ClosedAt, autoClosed: row.AutoClosed, reopenCount: row.ReopenCount })),
      approvals: requests.rows.filter(row => row.RequiresApproval || row.Status === 'Pending Approval' || !!row.ApprovalDecision || !!row.ApprovalNotes)
        .map(row => ({ ...approvalOverview(row, now), approvedAt: row.ApprovedAt, approverId: row.ApproverId,
          approverName: row.Approver?.Title, approverEmail: row.Approver?.EMail, nativeApprovalId: row.NativeApprovalId, nativeApprovalState: row.NativeApprovalState })),
      actions: actions.rows.map(row => ({ id: row.Id, actionType: row.ActionType || 'Unknown', resultState: row.ResultState || 'Pending',
        resultMessage: row.ResultMessage || undefined, ticketId: row.TicketId, created: row.Created, operationId: row.OperationId || '',
        actorName: row.Author?.Title, actorEmail: row.Author?.EMail, resolutionCode: row.ResolutionCode || undefined, newImpact: row.NewImpact || undefined })),
      publicUpdates: publicRows.rows.map(message), internalNotes: internalRows.rows.map(message), attachments,
      collection: {
        status: 'Complete', startedAtUtc, completedAtUtc: new Date().toISOString(),
        consistency: 'Live sequential reads; not an atomic snapshot. SharePoint permissions can security-trim results.',
        approvalsScope: 'Current approval fields for processed requests requiring approval, pending approval, or with recorded decision/notes; not a separate approval history.',
        attachmentScope: 'Metadata only for the same processed requests; no file contents or staging files.',
        limits: { pagesPerSource: auditPageLimit, rowsPerSource: auditRowLimit },
        sources: [requests.evidence, actions.evidence, publicRows.evidence, internalRows.evidence]
      }
    };
  }
}
