import {
  ChangeApprovalSignOffRow,
  ChangeRequestDetails,
  CHANGE_OFFICE,
  CHANGE_GOVERNANCE_LEAD_EMAIL,
  implementationRecord,
  concurrenceLabel,
  subsidiaryLine,
  recordCategories,
  changeSeverityLevels,
  changeTypes,
  normalizeLineItems,
  requiresProductManagerSignoff
} from './changeRequest';
import {
  DOCX_DOCUMENT_TEMPLATE,
  DOCX_STATIC_FILES
} from './changeRequestDocxAssets';
import { base64ToBytes, buildZipArchive, utf8ToBytes } from './zipBuilder';
import { buildChangeRequestPdfBytes } from './changeRequestPdf';

export interface ChangeRequestExportContext {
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
  attachments?: string[];
}

export function escapeXml(text?: string): string {
  const s = String(text || '');
  let clean = '';
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code === 0x09 || code === 0x0a || code === 0x0d || code >= 0x20) {
      clean += s.charAt(i);
    }
  }
  return clean
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function runPropsXml(bold = false, color?: string, size = 18): string {
  const bTag = bold ? '<w:b/>' : '';
  const cTag = color ? `<w:color w:val="${color}"/>` : '';
  return `<w:rPr><w:rFonts w:ascii="Century Gothic" w:hAnsi="Century Gothic"/>${bTag}${cTag}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`;
}

function paragraphXml(text: string, bold = false, color?: string, after = 40): string {
  const rpr = runPropsXml(bold, color, 18);
  return `<w:p><w:pPr><w:spacing w:after="${after}"/>${rpr}</w:pPr><w:r>${rpr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function multilineParagraphsXml(text?: string, fallback = '-'): string {
  const clean = (text || '').trim();
  const lines = clean ? clean.split(/\r?\n/) : [fallback];
  return lines
    .map((line, i) => paragraphXml(line || ' ', false, undefined, i === lines.length - 1 ? 0 : 40))
    .join('');
}

function bulletStepsXml(items: string[] | undefined, fallback: string, afterLast = 80): string {
  const normalized = normalizeLineItems(items);
  const rows = normalized.length ? normalized : [fallback];
  const rpr = runPropsXml(false, undefined, 18);
  return rows
    .map((step, idx) => {
      const after = idx === rows.length - 1 ? afterLast : 40;
      return `<w:p><w:pPr><w:pStyle w:val="ListBullet"/><w:spacing w:after="${after}"/>${rpr}</w:pPr><w:r>${rpr}<w:t xml:space="preserve">${escapeXml(step)}</w:t></w:r></w:p>`;
    })
    .join('');
}

function buildSignoffParagraphsXml(details: ChangeRequestDetails): string {
  const showPm = requiresProductManagerSignoff(details);
  const rpr = runPropsXml(false, undefined, 18);
  const bRpr = runPropsXml(true, '003366', 18);
  const pmName = details.productManagerName?.trim() || '-';
  const coName = details.changeOwnerName?.trim() || '-';
  const pmStatus = details.matrixManaged ? concurrenceLabel(details, 'Product Owner') : showPm ? `Digitally submitted (${pmName})` : '';
  const coStatus = details.matrixManaged ? concurrenceLabel(details, 'Change Owner') : details.requestorNameRole?.trim()
    ? `Digitally confirmed via Service Desk (${details.dateRaised || ''})`
    : 'Digitally submitted';

  if (showPm) {
    return (
      `<w:p><w:pPr><w:spacing w:before="80" w:after="40"/>${rpr}</w:pPr>` +
      `<w:r>${bRpr}<w:t>Product Manager Sign-off</w:t></w:r>` +
      `<w:r>${rpr}<w:tab/><w:tab/><w:tab/><w:tab/><w:tab/></w:r>` +
      `<w:r>${bRpr}<w:t>Change Owner Sign-off</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:after="40"/>${rpr}</w:pPr>` +
      `<w:r>${rpr}<w:t xml:space="preserve">Name: ${escapeXml(pmName)}</w:t></w:r>` +
      `<w:r>${rpr}<w:tab/><w:tab/><w:tab/><w:tab/></w:r>` +
      `<w:r>${rpr}<w:t xml:space="preserve">Name: ${escapeXml(coName)}</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:after="120"/>${rpr}</w:pPr>` +
      `<w:r>${rpr}<w:t xml:space="preserve">Signature: ${escapeXml(pmStatus)}</w:t></w:r>` +
      `<w:r>${rpr}<w:tab/><w:tab/></w:r>` +
      `<w:r>${rpr}<w:t xml:space="preserve">Signature: ${escapeXml(coStatus)}</w:t></w:r></w:p>`
    );
  }

  return (
    `<w:p><w:pPr><w:spacing w:before="80" w:after="40"/>${rpr}</w:pPr>` +
    `<w:r>${bRpr}<w:t>Change Owner Sign-off</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:spacing w:after="40"/>${rpr}</w:pPr>` +
    `<w:r>${rpr}<w:t xml:space="preserve">Name: ${escapeXml(coName)}</w:t></w:r></w:p>` +
    `<w:p><w:pPr><w:spacing w:after="120"/>${rpr}</w:pPr>` +
    `<w:r>${rpr}<w:t xml:space="preserve">Signature: ${escapeXml(coStatus)}</w:t></w:r></w:p>`
  );
}

export function formatLagTimestamp(iso?: string): string {
  if (!iso) return '-';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  try {
    return d.toLocaleString('en-NG', {
      timeZone: 'Africa/Lagos',
      year: 'numeric',
      month: 'short',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit'
    }) + ' WAT';
  } catch {
    return iso.slice(0, 16).replace('T', ' ') + ' UTC';
  }
}

export function officeRecord(details: ChangeRequestDetails): ChangeApprovalSignOffRow {
  const saved = details.complianceReview;
  const review = saved?.status === 'Verified' || saved?.status === 'Rejected' ? saved : undefined;
  const verified = review?.status === 'Verified';
  return {
    roleTitle: CHANGE_OFFICE,
    approverName: review?.reviewerName?.trim() || review?.reviewerEmail?.trim() || (review ? 'Reviewer unavailable' : 'Awaiting review'),
    approverEmail: review?.reviewerName?.trim() ? review.reviewerEmail?.trim() || '' : '',
    status: verified ? 'Approved' : review?.status === 'Rejected' ? 'Rejected' : 'Pending',
    verificationMethod: verified ? 'Completeness verified in IT Service Desk' :
      review?.status === 'Rejected' ? 'Returned for correction' : 'Pending review in IT Service Desk',
    decidedAt: formatLagTimestamp(review?.reviewedAt)
  };
}

export function officeStatus(row: ChangeApprovalSignOffRow): string {
  return row.status === 'Approved' ? 'Submitted' : row.status === 'Rejected' ? 'Returned' : 'Pending';
}

export function buildEffectiveApprovalLedger(
  details: ChangeRequestDetails,
  _ctx?: ChangeRequestExportContext
): ChangeApprovalSignOffRow[] {
  const rows: ChangeApprovalSignOffRow[] = [];

  if (details.matrixManaged) {
    const decisions = details.decisions || [];
    for (const item of decisions) {
      if (item.roleTitle === 'Product Owner' || item.roleTitle === 'Change Owner') continue;
      rows.push({ ...item, roleTitle: [item.code, item.roleTitle].filter(Boolean).join(' · '),
        decidedAt: formatLagTimestamp(item.decidedAt) });
    }
    for (const role of details.pendingRoles || []) {
      if (role.role === 'Product Owner' || role.role === 'Change Owner') continue;
      if (!decisions.some(d => d.roundId === details.roundId && d.roleTitle === role.role && d.code === role.code &&
        d.approverEmail === role.email)) {
        rows.push({ roleTitle: [role.code, role.role].filter(Boolean).join(' · '), approverName: role.email,
          approverEmail: role.email, status: 'Pending' });
      }
    }
    return rows;
  }
  for (const item of details.approvals || []) {
    if (/compliance|governance|execution queue/i.test(item.roleTitle) ||
        item.approverEmail?.toLowerCase() === CHANGE_GOVERNANCE_LEAD_EMAIL) continue;
    rows.push({ ...item, decidedAt: formatLagTimestamp(item.decidedAt) });
  }
  return rows;
}

function approvalCellXml(widthTwips: number, contentXml: string): string {
  return (
    `<w:tc><w:tcPr><w:tcW w:w="${widthTwips}" w:type="dxa"/>` +
    `<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/></w:tcBorders>` +
    `<w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>` +
    `<w:tcMar><w:top w:w="80" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>` +
    `</w:tcPr>${contentXml}</w:tc>`
  );
}

function buildApprovalRowsXml(rows: ChangeApprovalSignOffRow[]): string {
  return rows
    .map(row => {
      const appMark = row.status === 'Approved' ? '[X]' : '[  ]';
      const rejMark = row.status === 'Rejected' ? '[X]' : '[  ]';
      const rpr = runPropsXml(false, undefined, 18);
      const statusXml = row.roleTitle === CHANGE_OFFICE ? multilineParagraphsXml(officeStatus(row)) :
        `<w:p><w:pPr><w:spacing w:after="0"/>${rpr}</w:pPr>` +
        `<w:r>${rpr}<w:t xml:space="preserve">${appMark} Approved</w:t><w:br/><w:t xml:space="preserve">${rejMark} Not Approved</w:t></w:r></w:p>`;
      const nameText = row.approverEmail ? `${row.approverName}\n(${row.approverEmail})` : row.approverName;
      return (
        `<w:tr><w:trPr><w:jc w:val="center"/></w:trPr>` +
        approvalCellXml(2039, multilineParagraphsXml(row.roleTitle)) +
        approvalCellXml(3495, multilineParagraphsXml(nameText)) +
        approvalCellXml(1508, statusXml) +
        approvalCellXml(1530, multilineParagraphsXml(row.verificationMethod || (row.status === 'Approved' ? 'Digitally Approved' : 'Pending'), '-')) +
        approvalCellXml(1530, multilineParagraphsXml(row.decidedAt || '-', '-')) +
        `</w:tr>`
      );
    })
    .join('');
}

export function buildDocumentXml(details: ChangeRequestDetails, ctx?: ChangeRequestExportContext): string {
  const crRef = details.crReferenceId?.trim() || ctx?.ticketNumber || 'Pending Reference';
  const dateRaised = details.dateRaised || (ctx?.created ? ctx.created.slice(0, 10) : new Date().toISOString().slice(0, 10));
  const envLine = (['Staging', 'Production', 'DR'] as const)
    .map(env => `[${details.targetEnvironment === env ? 'X' : ' '}] ${env}`)
    .join(' ');
  const catLine = recordCategories(details)
    .map(cat => `[${(details.changeCategories || []).indexOf(cat) >= 0 ? 'X' : ' '}] ${cat}`)
    .join(' ');
  const priorityLine = changeSeverityLevels
    .map(lvl => `[${details.crPriority === lvl ? 'X' : ' '}] ${lvl}`)
    .join(' ');
  const impactLine = changeSeverityLevels
    .map(lvl => `[${details.impactLevel === lvl ? 'X' : ' '}] ${lvl}`)
    .join(' ');
  const riskLine = changeSeverityLevels
    .map(lvl => `[${details.riskLevel === lvl ? 'X' : ' '}] ${lvl}`)
    .join(' ');
  const downtimeLine = `[${details.scheduledDowntime === 'Yes' ? 'X' : ' '}] Yes [${details.scheduledDowntime === 'No' ? 'X' : ' '}] No`;

  const changeTypeParagraphs = changeTypes
    .map(ct => `[${details.changeType === ct.key ? 'X' : ' '}] ${ct.templateLabel}`)
    .map((line, i, arr) => paragraphXml(line, false, undefined, i === arr.length - 1 ? 0 : 20))
    .join('');

  const attachmentText = (ctx?.attachments?.length || details.attachedDocuments?.length)
    ? `Attached files: ${(ctx?.attachments || details.attachedDocuments || []).join(', ')}`
    : '';
  const riskText = [details.riskAssessmentSummary?.trim(), attachmentText].filter(Boolean).join('\n');
  const scopeText = [
    details.scopeOfWork?.trim(),
    details.targetCloudPlatform ? `Target Platform: ${details.targetCloudPlatform}` : '',
    details.priorTicketRef ? `Prior Ticket Lineage: ${details.priorTicketRef}` : '',
    details.sourceResourceId ? `Source Resource ID: ${details.sourceResourceId}` : '',
    details.cabMeeting?.teamsJoinUrl ? `CAB Teams Meeting Link: ${details.cabMeeting.teamsJoinUrl} (${formatLagTimestamp(details.cabMeeting.scheduledStartIso)})` : ''
  ].filter(Boolean).join('\n');

  const ledgerRows = buildEffectiveApprovalLedger(details, ctx);

  let xml = DOCX_DOCUMENT_TEMPLATE;
  const section = xml.lastIndexOf('<w:tbl>', xml.indexOf('7. APPROVALS'));
  const end = xml.indexOf('</w:tbl>', xml.indexOf('__XML_BLOCK_APPROVAL_ROWS__')) + 8;
  const block = xml.slice(section, end);
  const office = block.replace('7. APPROVALS &amp; SIGN-OFF', '7. SUBMITTED BY')
    .replace('Approver Name', 'Submitted by').replace('Signature', 'Verification')
    .replace('__XML_BLOCK_APPROVAL_ROWS__', () => buildApprovalRowsXml([officeRecord(details)]));
  const approvals = block.replace('7. APPROVALS', '8. APPROVALS')
    .replace(/ w14:(?:paraId|textId)="[^"]+"/g, '');
  xml = xml.slice(0, section) + office + '<w:p/>' + approvals + xml.slice(end);
  const textTokens: Record<string, string> = {
    ISSUED_BY: CHANGE_OFFICE,
    CR_REFERENCE_ID: crRef,
    DATE_RAISED: dateRaised,
    REQUESTOR_NAME: details.requestorNameRole?.trim() || ctx?.requesterName || '-',
    BUSINESS_UNIT: (details.businessUnit?.trim() || '-') + (details.primarySubsidiary ? ' / ' + subsidiaryLine(details) : ''),
    APPLICATION_NAME: details.applicationOrServiceName?.trim() || '-',
    TARGET_ENV_CHECKBOXES: envLine,
    CHANGE_TITLE: details.changeTitle?.trim() || '-',
    CATEGORY_CHECKBOXES: catLine,
    PRIORITY_CHECKBOXES: priorityLine,
    IMPACT_CHECKBOXES: impactLine,
    RISK_CHECKBOXES: riskLine,
    DOWNTIME_CHECKBOXES: downtimeLine,
    EXPECTED_DOWNTIME: details.scheduledDowntime === 'Yes' ? (details.expectedDowntimeDuration?.trim() || 'TBD') : 'None / N/A',
    SCHEDULED_DATE: details.scheduledDate?.trim() || '-',
    ESTIMATED_DURATION: details.estimatedDuration?.trim() || '-',
    PLANNED_START: details.plannedStartTime?.trim() || '-',
    PLANNED_END: details.plannedEndTime?.trim() || '-',
    ASSIGNED_IMPLEMENTERS: [details.assignedImplementers?.trim(), details.routedAgentName ? `Assigned Agent: ${details.routedAgentName}` : ''].filter(Boolean).join(' | ') || '-',
    ESTIMATED_TTR: details.estimatedTtr?.trim() || '-',
    ROLLBACK_OWNER: details.rollbackOwner?.trim() || '-'
  };

  for (const token of Object.keys(textTokens)) {
    const escaped = escapeXml(textTokens[token]);
    xml = xml.replace(`{{${token}}}`, () => escaped);
  }

  const blockTokens: Record<string, string> = {
    CHANGE_DESCRIPTION: multilineParagraphsXml(details.changeDescription),
    CHANGE_TYPE_CHECKBOXES: changeTypeParagraphs,
    CLASSIFICATION_RATIONALE: multilineParagraphsXml(details.classificationRationale),
    BUSINESS_JUSTIFICATION: multilineParagraphsXml(details.businessJustification),
    SCOPE_OF_WORK: multilineParagraphsXml(scopeText),
    RISK_ASSESSMENT: multilineParagraphsXml(riskText, 'Supported risk assessment uploaded in Service Desk attachments.'),
    OPERATIONAL_IMPACT: multilineParagraphsXml(details.businessTechnicalImpact),
    DEPENDENCIES: multilineParagraphsXml(details.dependencies, 'None'),
    PRE_DEPLOYMENT_TESTING: multilineParagraphsXml(
      [details.preDeploymentTestingSummary?.trim(), attachmentText].filter(Boolean).join('\n'),
      'Pre-deployment checks confirmed.'
    ),
    ROLLBACK_TRIGGERS: multilineParagraphsXml(details.rollbackTriggers),
    EXECUTION_STEPS: bulletStepsXml(details.executionSteps, 'Step 1: Execute approved deployment runbook.', 80),
    SMOKE_TESTS: bulletStepsXml(details.postDeploymentSmokeTests, 'Verification 1: Confirm production service health.', 80),
    ROLLBACK_AND_SIGNOFF: bulletStepsXml(details.rollbackSteps, 'Step 1: Restore previous known stable state.', 80) + buildSignoffParagraphsXml(details),
    APPROVAL_ROWS: buildApprovalRowsXml(ledgerRows)
  };

  for (const token of Object.keys(blockTokens)) {
    const blockXml = blockTokens[token];
    xml = xml.replace(`__XML_BLOCK_${token}__`, () => blockXml);
  }

  const result = implementationRecord(details);
  if (result) {
    const endTable = xml.lastIndexOf('</w:tbl>') + 8;
    xml = xml.slice(0, endTable) + multilineParagraphsXml('9. IMPLEMENTATION & REVIEW') + multilineParagraphsXml(result) + xml.slice(endTable);
  }
  return xml;
}

export function buildChangeRequestDocxBytes(details: ChangeRequestDetails, ctx?: ChangeRequestExportContext): Uint8Array {
  const entries = Object.keys(DOCX_STATIC_FILES).map(name => ({
    name,
    data: base64ToBytes(DOCX_STATIC_FILES[name])
  }));
  entries.push({
    name: 'word/document.xml',
    data: utf8ToBytes(buildDocumentXml(details, ctx))
  });
  return buildZipArchive(entries);
}

export function buildChangeRequestPdfDocumentBytes(details: ChangeRequestDetails, ctx?: ChangeRequestExportContext): Uint8Array {
  const ledgerRows = buildEffectiveApprovalLedger(details, ctx);
  return buildChangeRequestPdfBytes(details, ledgerRows, ctx, officeRecord(details));
}

export function downloadBinaryFile(filename: string, bytes: Uint8Array, mimeType: string): void {
  if (typeof document === 'undefined' || typeof Blob === 'undefined' || typeof URL === 'undefined') {
    return;
  }
  const safeBuffer = new Uint8Array(bytes.byteLength);
  safeBuffer.set(bytes);
  const blob = new Blob([safeBuffer.buffer], { type: mimeType });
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
