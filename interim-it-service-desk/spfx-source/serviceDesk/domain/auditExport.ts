import {
  AgentTicket,
  AuditActionRecord,
  ControlledAuditSummary,
  PendingApprovalOverview,
  RequestSummary
} from './tickets';
import {
  escapeCsvField,
  exportApprovalsToCsv,
  exportAuditTrailToCsv,
  exportTicketsToCsv
} from './export';
import { buildZipArchive, utf8ToBytes } from './zipBuilder';

export interface AuditMessageRecord {
  id: number;
  ticketId: number;
  sourceActionId?: number;
  actorName?: string;
  actorEmail?: string;
  occurredAt: string;
  messageText: string;
}

export interface AuditAttachmentManifestRow {
  ticketId: number;
  ticketNumber: string;
  fileName: string;
  serverRelativeUrl: string;
}

export interface AuditCollectionEvidence {
  status: 'Complete';
  startedAtUtc: string;
  completedAtUtc: string;
  consistency: string;
  approvalsScope: string;
  attachmentScope: string;
  limits: { pagesPerSource: number; rowsPerSource: number };
  sources: { list: string; scope: string; pages: number; rows: number }[];
}

export interface ControlledAuditArchiveInput {
  generatedAtUtc?: string;
  collection?: AuditCollectionEvidence;
  exportedBy: string;
  siteUrl: string;
  requests: (AgentTicket | RequestSummary)[];
  approvals: PendingApprovalOverview[];
  actions: AuditActionRecord[];
  publicUpdates: AuditMessageRecord[];
  internalNotes: AuditMessageRecord[];
  attachments: AuditAttachmentManifestRow[];
}

export interface ControlledAuditArchiveResult {
  filename: string;
  bytes: Uint8Array;
  summary: ControlledAuditSummary;
}

export function exportAttachmentsManifestToCsv(rows: AuditAttachmentManifestRow[]): string {
  const headers = [
    'Ticket ID',
    'Ticket Reference',
    'File Name',
    'Server Relative URL'
  ];

  const csvRows = rows.map(row => [
    row.ticketId,
    row.ticketNumber || '',
    row.fileName || '',
    row.serverRelativeUrl || ''
  ].map(escapeCsvField).join(','));

  return [headers.join(','), ...csvRows].join('\r\n');
}

export function buildControlledAuditArchive(
  input: ControlledAuditArchiveInput
): ControlledAuditArchiveResult {
  const generatedAtUtc = input.generatedAtUtc || new Date().toISOString();
  const dateStamp = generatedAtUtc.slice(0, 10);
  const timeStamp = generatedAtUtc.slice(11, 19).replace(/:/g, '');
  const filename = `exampleorg-servicedesk-controlled-audit-${dateStamp}-${timeStamp}Z.zip`;

  const requestsCsv = exportTicketsToCsv(input.requests);
  const approvalsCsv = exportApprovalsToCsv(input.approvals);
  const actionsAuditCsv = exportAuditTrailToCsv(input.actions);
  const attachmentsManifestCsv = exportAttachmentsManifestToCsv(input.attachments);

  const manifest = {
    schemaVersion: input.collection ? '1.1' : '1.0',
    collection: input.collection,
    generatedAtUtc,
    exportedBy: input.exportedBy,
    siteUrl: input.siteUrl,
    counts: {
      requests: input.requests.length,
      approvals: input.approvals.length,
      actions: input.actions.length,
      publicUpdates: input.publicUpdates.length,
      internalNotes: input.internalNotes.length,
      attachments: input.attachments.length
    },
    migrationKeys: {
      requestPrimaryKey: 'id',
      requestReferenceKey: 'ticketNumber',
      actionOperationKey: 'operationId',
      lineageKeys: ['priorTicketRef', 'sourceResourceId']
    }
  };

  const entries = [
    { name: 'manifest.json', data: utf8ToBytes(JSON.stringify(manifest, null, 2)) },
    { name: 'requests.csv', data: utf8ToBytes('\uFEFF' + requestsCsv) },
    { name: 'requests.json', data: utf8ToBytes(JSON.stringify(input.requests, null, 2)) },
    { name: 'approvals.csv', data: utf8ToBytes('\uFEFF' + approvalsCsv) },
    { name: 'approvals.json', data: utf8ToBytes(JSON.stringify(input.approvals, null, 2)) },
    { name: 'actions_audit.csv', data: utf8ToBytes('\uFEFF' + actionsAuditCsv) },
    { name: 'public_updates.json', data: utf8ToBytes(JSON.stringify(input.publicUpdates, null, 2)) },
    { name: 'internal_notes.json', data: utf8ToBytes(JSON.stringify(input.internalNotes, null, 2)) },
    { name: 'attachments_manifest.csv', data: utf8ToBytes('\uFEFF' + attachmentsManifestCsv) }
  ];

  const bytes = buildZipArchive(entries);

  const summary: ControlledAuditSummary = {
    generatedAtUtc,
    exportedBy: input.exportedBy,
    siteUrl: input.siteUrl,
    requestCount: input.requests.length,
    approvalCount: input.approvals.length,
    actionCount: input.actions.length,
    publicUpdateCount: input.publicUpdates.length,
    internalNoteCount: input.internalNotes.length,
    attachmentCount: input.attachments.length,
    archiveBytes: bytes.byteLength
  };

  return { filename, bytes, summary };
}

export function downloadBinaryZip(filename: string, bytes: Uint8Array): void {
  if (typeof document === 'undefined' || typeof Blob === 'undefined' || typeof URL === 'undefined') {
    return;
  }
  const safeBuffer = new Uint8Array(bytes.byteLength);
  safeBuffer.set(bytes);
  const blob = new Blob([safeBuffer.buffer], { type: 'application/zip' });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.setAttribute('href', url);
  anchor.setAttribute('download', filename);
  anchor.style.visibility = 'hidden';
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
