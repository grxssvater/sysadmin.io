import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import {
  ChangeRequestDetails,
  subsidiaryLine,
  implementationRecord,
  concurrenceLabel,
  normalizeLineItems,
  parseChangeRequestPayload,
  requiresProductManagerSignoff
} from '../domain/changeRequest';
import {
  ChangeRequestExportContext,
  buildChangeRequestDocxBytes,
  buildChangeRequestPdfDocumentBytes,
  buildEffectiveApprovalLedger,
  officeRecord,
  officeStatus,
  downloadBinaryFile
} from '../domain/changeRequestExport';
import { TicketAttachment } from '../domain/attachments';

export interface IChangeRequestSummaryProps {
  changeRequest?: ChangeRequestDetails;
  changeRequestPayload?: string;
  changeWorkflowStage?: string;
  ticketNumber?: string;
  created?: string;
  requesterName?: string;
  requesterEmail?: string;
  status?: string;
  approvalDecision?: string;
  approverName?: string;
  approverEmail?: string;
  approvedAt?: string;
  approvalOperationId?: string;
  nativeApprovalId?: string;
  cabMeetingUrl?: string;
  cabMeetingScheduledAt?: string;
  priorTicketRef?: string;
  sourceResourceId?: string;
  attachments?: TicketAttachment[];
}

export default function ChangeRequestSummary(props: IChangeRequestSummaryProps): React.ReactElement | undefined {
  const baseDetails = props.changeRequest || parseChangeRequestPayload(props.changeRequestPayload);
  if (!baseDetails) return undefined;

  const details: ChangeRequestDetails = {
    ...baseDetails,
    cabMeeting: (props.cabMeetingUrl || baseDetails.cabMeeting?.teamsJoinUrl)
      ? {
          ...baseDetails.cabMeeting,
          teamsJoinUrl: props.cabMeetingUrl || baseDetails.cabMeeting?.teamsJoinUrl,
          scheduledStartIso: props.cabMeetingScheduledAt || baseDetails.cabMeeting?.scheduledStartIso
        }
      : baseDetails.cabMeeting
  };

  const exportCtx: ChangeRequestExportContext = {
    ticketNumber: props.ticketNumber,
    created: props.created,
    requesterName: props.requesterName,
    requesterEmail: props.requesterEmail,
    status: props.status,
    approvalDecision: props.approvalDecision,
    approverName: props.approverName,
    approverEmail: props.approverEmail,
    approvedAt: props.approvedAt,
    approvalOperationId: props.approvalOperationId,
    nativeApprovalId: props.nativeApprovalId,
    attachments: props.attachments?.map(a => a.name)
  };

  const office = officeRecord(details);
  const ledger = buildEffectiveApprovalLedger(details, exportCtx);
  const showPm = requiresProductManagerSignoff(details);
  const safeFileBase = (details.crReferenceId || props.ticketNumber || 'Change-Request').replace(/[^A-Za-z0-9_-]+/g, '-');

  const handleDownloadDocx = (): void => {
    const bytes = buildChangeRequestDocxBytes(details, exportCtx);
    downloadBinaryFile(
      `${safeFileBase}-Change-Request-Record.docx`,
      bytes,
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    );
  };

  const handleDownloadPdf = (): void => {
    const bytes = buildChangeRequestPdfDocumentBytes(details, exportCtx);
    downloadBinaryFile(`${safeFileBase}-Change-Request-Record.pdf`, bytes, 'application/pdf');
  };

  return (
    <div style={{ marginTop: 14, marginBottom: 16, border: '1px solid #d3d3d3', borderRadius: 8, background: '#ffffff', padding: 14 }}>
      <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', alignItems: 'center', gap: 10, paddingBottom: 12, borderBottom: '1px solid #e1e5ea', marginBottom: 12 }}>
        <div>
          <div style={{ fontSize: 11, fontWeight: 700, textTransform: 'uppercase', color: '#003366' }}>
            ExampleOrg Change Request Record (RFC)
          </div>
          <div style={{ fontSize: 15, fontWeight: 700, color: '#201f1e' }}>
            {details.crReferenceId || props.ticketNumber || 'Pending Reference'}: {details.changeTitle || 'Change Request'}
          </div>
        </div>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
          <PrimaryButton
            text="Download Official Word (.docx)"
            iconProps={{ iconName: 'WordDocument' }}
            onClick={handleDownloadDocx}
          />
          <DefaultButton
            text="Download Official PDF (.pdf)"
            iconProps={{ iconName: 'PDF' }}
            onClick={handleDownloadPdf}
          />
        </div>
      </div>

      {details.referenceHistory?.map(change => <p key={change.previous}>
        {change.previous} superseded by {change.replacement} · {change.reason}
      </p>)}
      {details.matrixManaged && <p role="status">
        <strong>{props.ticketNumber}</strong> · {props.changeWorkflowStage?.replace(/([a-z])([A-Z])/g, '$1 $2')}
        {details.catalogueId && <> · Catalogue {details.catalogueId}</>}
      </p>}
      {details.cabMeeting?.teamsJoinUrl && (
        <MessageBar messageBarType={MessageBarType.info} style={{ marginBottom: 12 }}>
          <strong>CAB Deliberation Meeting Scheduled:</strong>{' '}
          {details.cabMeeting.scheduledStartIso ? new Date(details.cabMeeting.scheduledStartIso).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' }) + ' WAT' : ''}{' '}
          <Link href={details.cabMeeting.teamsJoinUrl} target="_blank" rel="noopener noreferrer" style={{ marginLeft: 8, fontWeight: 600 }}>
            Join Microsoft Teams CAB Meeting
          </Link>
        </MessageBar>
      )}

      {details.routedTeamName && (
        <MessageBar messageBarType={MessageBarType.success} style={{ marginBottom: 12 }}>
          <strong>Dispatched Execution Queue:</strong> {details.routedTeamName}
          {details.routedAgentName ? ` | Assigned To: ${details.routedAgentName}` : ' (Awaiting Team Pickup)'}
        </MessageBar>
      )}

      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: 10, background: '#f4f6f9', padding: 10, borderRadius: 6, marginBottom: 12, fontSize: 12.5 }}>
        <div><strong>Subsidiaries (primary first):</strong> {subsidiaryLine(details)}</div>
        <div><strong>Requestor:</strong> {details.requestorNameRole || props.requesterName || '-'}</div>
        <div><strong>Business Unit:</strong> {details.businessUnit || '-'}</div>
        <div><strong>Application / Service:</strong> {details.applicationOrServiceName || '-'}</div>
        <div><strong>Target Environment:</strong> {details.targetEnvironment || '-'}</div>
        <div><strong>Change Type:</strong> {details.changeType || '-'}</div>
        <div><strong>Priority / Impact / Risk:</strong> {details.crPriority || '-'} / {details.impactLevel || '-'} / {details.riskLevel || '-'}</div>
        <div><strong>Categories:</strong> {(details.changeCategories || []).join(', ') || '-'}</div>
        <div><strong>Scheduled Downtime:</strong> {details.scheduledDowntime === 'Yes' ? `Yes (${details.expectedDowntimeDuration || 'TBD'})` : 'No'}</div>
        <div><strong>Planned Window:</strong> {details.scheduledDate || '-'} ({details.plannedStartTime || '-'} to {details.plannedEndTime || '-'})</div>
        <div><strong>Duration / TTR:</strong> {details.estimatedDuration || '-'} / Rollback TTR: {details.estimatedTtr || '-'}</div>
        {(details.priorTicketRef || props.priorTicketRef) && (
          <div><strong>Prior Ticket Lineage:</strong> <code>{details.priorTicketRef || props.priorTicketRef}</code></div>
        )}
        {(details.sourceResourceId || props.sourceResourceId) && (
          <div><strong>Source Resource ID:</strong> <code>{details.sourceResourceId || props.sourceResourceId}</code></div>
        )}
      </div>

      <dl aria-label="Change Request sections" style={{ margin: 0, display: 'grid', gap: 8, fontSize: 13 }}>
        <div><strong>Classification Rationale:</strong> {details.classificationRationale || '-'}</div>
        <div><strong>Business Justification:</strong> {details.businessJustification || '-'}</div>
        <div><strong>Scope of Work:</strong> {details.scopeOfWork || '-'}</div>
        <div><strong>Business / Technical Impact:</strong> {details.businessTechnicalImpact || '-'}</div>
        <div><strong>Dependencies:</strong> {details.dependencies || 'None'}</div>
        <div><strong>Assigned Implementers:</strong> {details.assignedImplementers || '-'}</div>
        <div>
          <strong>Step-by-Step Execution Plan:</strong>
          <ul style={{ margin: '4px 0', paddingLeft: 18 }}>
            {normalizeLineItems(details.executionSteps).map((s, i) => <li key={i}>{s}</li>)}
          </ul>
        </div>
        <div><strong>Pre-Deployment Testing:</strong> {details.preDeploymentTestingSummary || '-'}</div>
        <div>
          <strong>Post-Deployment Smoke Tests:</strong>
          <ul style={{ margin: '4px 0', paddingLeft: 18 }}>
            {normalizeLineItems(details.postDeploymentSmokeTests).map((s, i) => <li key={i}>{s}</li>)}
          </ul>
        </div>
        <div><strong>Rollback Triggers:</strong> {details.rollbackTriggers || '-'}</div>
        <div><strong>Rollback Owner:</strong> {details.rollbackOwner || '-'}</div>
        <div>
          <strong>Rollback Steps:</strong>
          <ul style={{ margin: '4px 0', paddingLeft: 18 }}>
            {normalizeLineItems(details.rollbackSteps).map((s, i) => <li key={i}>{s}</li>)}
          </ul>
        </div>
        <div>
          <strong>Change Owner:</strong> {details.changeOwnerName || '-'}
          {showPm && <> &middot; <strong>Product Manager:</strong> {details.productManagerName || '-'}</>}
        </div>
      </dl>

      {details.matrixManaged && <section aria-label="Owner concurrence">
        <h3>Owner concurrence</h3>
        <div>Change Owner · {concurrenceLabel(details, 'Change Owner')}</div>
        {showPm && <div>Product Owner · {concurrenceLabel(details, 'Product Owner')}</div>}
      </section>}
      <section aria-label="Submitted by" style={{ marginTop: 14 }}>
        <h3>7. Submitted by</h3>
        <div><strong>{office.roleTitle}</strong></div>
        <div>{office.approverName} {office.approverEmail && '(' + office.approverEmail + ')'}</div>
        <div>{officeStatus(office)} · {office.verificationMethod} · {office.decidedAt}</div>
      </section>
      <div style={{ marginTop: 14 }}>
        <div style={{ background: '#003366', color: '#ffffff', padding: '6px 10px', fontWeight: 700, fontSize: 12, borderRadius: '4px 4px 0 0' }}>
          8. APPROVALS &amp; SIGN-OFF
        </div>
        {!ledger.length && <p>No CAB or executive decisions recorded.</p>}
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12, border: '1px solid #d3d3d3' }}>
            <thead>
              <tr style={{ background: '#f4f6f9', color: '#003366', textAlign: 'left' }}>
                <th style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>Role / Stakeholder</th>
                <th style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>Approver</th>
                <th style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>Status</th>
                <th style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>Verification Method</th>
                <th style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>Date</th>
              </tr>
            </thead>
            <tbody>
              {ledger.map((row, idx) => (
                <tr key={idx}>
                  <td style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>{row.roleTitle}</td>
                  <td style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>{row.approverName}{row.approverEmail ? ` (${row.approverEmail})` : ''}</td>
                  <td style={{ padding: '6px 8px', border: '1px solid #d3d3d3', fontWeight: 600, color: row.status === 'Approved' ? '#107c10' : row.status === 'Rejected' ? '#a4262c' : '#9a5a00' }}>
                    {row.status}
                  </td>
                  <td style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>{row.verificationMethod || '-'}</td>
                  <td style={{ padding: '6px 8px', border: '1px solid #d3d3d3' }}>{row.decidedAt || '-'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
      {implementationRecord(details) && <section><h3>9. Implementation and review</h3>
        <p style={{whiteSpace:'pre-wrap'}}>{implementationRecord(details)}</p></section>}
    </div>
  );
}
