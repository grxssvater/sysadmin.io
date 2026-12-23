import {
  ChangeApprovalSignOffRow,
  ChangeRequestDetails,
  CHANGE_OFFICE,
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
  PDF_LOGO_HEIGHT,
  PDF_LOGO_RGB_ZLIB_BASE64,
  PDF_LOGO_WIDTH
} from './changeRequestDocxAssets';
import { base64ToBytes, utf8ToBytes } from './zipBuilder';

export interface PdfContextMeta {
  ticketNumber?: string;
  created?: string;
  requesterName?: string;
  attachments?: string[];
}

const PAGE_W = 612; // 8.5 in Letter (matches 12240 twips)
const PAGE_H = 792; // 11.0 in Letter (matches 15840 twips)
const MARGIN = 54;  // 0.75 in (matches 1080 twips)
const CONTENT_W = PAGE_W - MARGIN * 2; // 504 pt
const LINE_H = 12;
const FONT_SZ = 8.5;

function toWinAnsiSafe(text: string): string {
  return String(text || '')
    .replace(/\u2014|\u2013/g, '-')
    .replace(/\u2018|\u2019/g, "'")
    .replace(/\u201C|\u201D/g, '"')
    .replace(/\u2022/g, '*')
    .replace(/[^\x20-\x7E\xA0-\xFF]/g, ' ');
}

function pdfEscape(text: string): string {
  return toWinAnsiSafe(text)
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)');
}

function wrapText(text: string, maxWidthPt: number, fontSize = FONT_SZ, bold = false): string[] {
  const avgCharW = fontSize * (bold ? 0.56 : 0.50);
  const maxChars = Math.max(12, Math.floor(maxWidthPt / avgCharW));
  const out: string[] = [];
  const rawLines = toWinAnsiSafe(text || '-').split(/\r?\n/);
  for (const para of rawLines) {
    const trimmed = para.replace(/\s+$/, '');
    if (!trimmed) {
      out.push('');
      continue;
    }
    const words = trimmed.split(/\s+/);
    let current = '';
    for (const word of words) {
      if (word.length > maxChars) {
        if (current) {
          out.push(current);
          current = '';
        }
        for (let i = 0; i < word.length; i += maxChars) {
          out.push(word.slice(i, i + maxChars));
        }
        continue;
      }
      const next = current ? `${current} ${word}` : word;
      if (next.length <= maxChars) {
        current = next;
      } else {
        out.push(current);
        current = word;
      }
    }
    if (current) out.push(current);
  }
  return out.length ? out : [''];
}

interface TableCellSpec {
  width: number;
  text: string;
  fill?: [number, number, number];
  bold?: boolean;
  textColor?: [number, number, number];
}

class PdfDocCanvas {
  public pages: string[] = [];
  private ops: string[] = [];
  private cursorY = PAGE_H - MARGIN;

  public startPage(): void {
    if (this.ops.length > 0) {
      this.pages.push(this.ops.join('\n'));
    }
    this.ops = [];
    this.cursorY = PAGE_H - MARGIN;
  }

  public ensureSpace(neededHeight: number): void {
    if (this.cursorY - neededHeight < MARGIN) {
      this.startPage();
    }
  }

  public advance(pts: number): void {
    this.cursorY -= pts;
  }

  public drawLogoAndTitle(): void {
    const logoRenderW = 72;
    const logoRenderH = Math.round((logoRenderW * PDF_LOGO_HEIGHT) / PDF_LOGO_WIDTH);
    const logoX = MARGIN + (CONTENT_W - logoRenderW) / 2;
    const logoY = this.cursorY - logoRenderH;
    this.ops.push(`q ${logoRenderW} 0 0 ${logoRenderH} ${logoX.toFixed(2)} ${logoY.toFixed(2)} cm /Im1 Do Q`);
    this.cursorY = logoY - 12;

    const title = 'CHANGE REQUEST FORM';
    const titleX = MARGIN + (CONTENT_W - title.length * 6.4) / 2;
    this.ops.push(`BT /F2 11 Tf 0.000 0.200 0.400 rg ${titleX.toFixed(2)} ${this.cursorY.toFixed(2)} Td (${pdfEscape(title)}) Tj ET`);
    this.cursorY -= 16;
  }

  public drawSectionBanner(title: string): void {
    const h = 19;
    this.ensureSpace(h + 26);
    const topY = this.cursorY;
    const y = topY - h;
    // Navy #003366
    this.ops.push(`0.000 0.200 0.400 rg ${MARGIN} ${y.toFixed(2)} ${CONTENT_W} ${h} re f`);
    this.ops.push(`0.827 0.827 0.827 RG 0.5 w ${MARGIN} ${y.toFixed(2)} ${CONTENT_W} ${h} re S`);
    this.ops.push(`BT /F2 9 Tf 1 1 1 rg ${(MARGIN + 6).toFixed(2)} ${(y + 6).toFixed(2)} Td (${pdfEscape(title)}) Tj ET`);
    this.cursorY = y - 6;
  }

  public drawTableRow(cells: TableCellSpec[]): void {
    const cellLines = cells.map(c => wrapText(c.text, c.width - 10, FONT_SZ, Boolean(c.bold)));
    const maxLines = Math.max(...cellLines.map(l => l.length));
    const rowH = Math.max(18, maxLines * LINE_H + 8);
    this.ensureSpace(rowH);

    const rowBottom = this.cursorY - rowH;
    let x = MARGIN;
    for (let i = 0; i < cells.length; i++) {
      const c = cells[i];
      const fill = c.fill || [1, 1, 1];
      this.ops.push(`${fill[0].toFixed(3)} ${fill[1].toFixed(3)} ${fill[2].toFixed(3)} rg ${x.toFixed(2)} ${rowBottom.toFixed(2)} ${c.width.toFixed(2)} ${rowH.toFixed(2)} re f`);
      this.ops.push(`0.827 0.827 0.827 RG 0.5 w ${x.toFixed(2)} ${rowBottom.toFixed(2)} ${c.width.toFixed(2)} ${rowH.toFixed(2)} re S`);
      const tc = c.textColor || [0.1, 0.1, 0.1];
      const font = c.bold ? '/F2' : '/F1';
      const lines = cellLines[i];
      let textY = this.cursorY - 11.5;
      for (const line of lines) {
        this.ops.push(`BT ${font} ${FONT_SZ} Tf ${tc[0].toFixed(3)} ${tc[1].toFixed(3)} ${tc[2].toFixed(3)} rg ${(x + 5).toFixed(2)} ${textY.toFixed(2)} Td (${pdfEscape(line)}) Tj ET`);
        textY -= LINE_H;
      }
      x += c.width;
    }
    this.cursorY = rowBottom;
  }

  public drawLabelHintParagraph(label: string, hint: string, items: string[]): void {
    const headerLines = wrapText(`${label} ${hint}`, CONTENT_W, FONT_SZ, false);
    this.ensureSpace(headerLines.length * LINE_H + 22);
    let y = this.cursorY - 10;
    for (let i = 0; i < headerLines.length; i++) {
      const font = i === 0 ? '/F2' : '/F1';
      const color = i === 0 ? '0.000 0.200 0.400 rg' : '0.25 0.25 0.25 rg';
      this.ops.push(`BT ${font} ${FONT_SZ} Tf ${color} ${MARGIN} ${y.toFixed(2)} Td (${pdfEscape(headerLines[i])}) Tj ET`);
      y -= LINE_H;
    }
    this.cursorY = y - 2;

    for (const item of items) {
      const wrapped = wrapText(`* ${item}`, CONTENT_W - 14, FONT_SZ, false);
      this.ensureSpace(wrapped.length * LINE_H + 2);
      for (const line of wrapped) {
        this.ops.push(`BT /F1 ${FONT_SZ} Tf 0.1 0.1 0.1 rg ${(MARGIN + 10).toFixed(2)} ${(this.cursorY - 8).toFixed(2)} Td (${pdfEscape(line)}) Tj ET`);
        this.cursorY -= LINE_H;
      }
    }
    this.cursorY -= 6;
  }

  public drawSignoffBlock(details: ChangeRequestDetails): void {
    const showPm = requiresProductManagerSignoff(details);
    const pmName = details.productManagerName?.trim() || '-';
    const coName = details.changeOwnerName?.trim() || '-';
    const ownerSignature = details.matrixManaged ? 'Signature: ' + concurrenceLabel(details, 'Change Owner') : 'Signature: Digitally submitted via Service Desk';
    const lines = showPm
      ? [
          { left: 'Product Manager Sign-off', right: 'Change Owner Sign-off', bold: true },
          { left: `Name: ${pmName}`, right: `Name: ${coName}`, bold: false },
          { left: details.matrixManaged ? 'Signature: ' + concurrenceLabel(details, 'Product Owner') : `Signature: Digitally submitted (${pmName})`, right: ownerSignature, bold: false }
        ]
      : [
          { left: 'Change Owner Sign-off', right: '', bold: true },
          { left: `Name: ${coName}`, right: '', bold: false },
          { left: ownerSignature, right: '', bold: false }
        ];
    this.ensureSpace(lines.length * 14 + 10);
    for (const row of lines) {
      const y = this.cursorY - 10;
      const font = row.bold ? '/F2' : '/F1';
      const color = row.bold ? '0.000 0.200 0.400 rg' : '0.1 0.1 0.1 rg';
      this.ops.push(`BT ${font} ${FONT_SZ} Tf ${color} ${MARGIN} ${y.toFixed(2)} Td (${pdfEscape(row.left)}) Tj ET`);
      if (row.right) {
        this.ops.push(`BT ${font} ${FONT_SZ} Tf ${color} ${(MARGIN + 260).toFixed(2)} ${y.toFixed(2)} Td (${pdfEscape(row.right)}) Tj ET`);
      }
      this.cursorY -= 14;
    }
    this.cursorY -= 6;
  }

  public finalize(): string[] {
    if (this.ops.length > 0) {
      this.pages.push(this.ops.join('\n'));
      this.ops = [];
    }
    return this.pages;
  }
}

const LABEL_BG: [number, number, number] = [0.957, 0.965, 0.976]; // #F4F6F9
const LABEL_FG: [number, number, number] = [0.000, 0.200, 0.400]; // #003366
const HDR_BG: [number, number, number] = [0.000, 0.200, 0.400];   // #003366
const WHITE: [number, number, number] = [1, 1, 1];

export function buildChangeRequestPdfBytes(
  details: ChangeRequestDetails,
  approvalRows: ChangeApprovalSignOffRow[],
  ctx?: PdfContextMeta,
  office?: ChangeApprovalSignOffRow
): Uint8Array {
  const c = new PdfDocCanvas();
  c.startPage();
  c.drawLogoAndTitle();

  const crRef = details.crReferenceId?.trim() || ctx?.ticketNumber || 'Pending Reference';
  const dateRaised = details.dateRaised || (ctx?.created ? ctx.created.slice(0, 10) : new Date().toISOString().slice(0, 10));

  // Issued By row
  c.drawTableRow([
    { width: 108, text: 'Issued By:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: CHANGE_OFFICE }
  ]);
  c.advance(8);

  // Section 1
  c.drawSectionBanner('1. GENERAL INFORMATION');
  const envText = (['Staging', 'Production', 'DR'] as const)
    .map(env => `[${details.targetEnvironment === env ? 'X' : ' '}] ${env}`)
    .join('  ');
  c.drawTableRow([
    { width: 108, text: 'CR Reference ID:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: crRef },
    { width: 108, text: 'Date Raised:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: dateRaised }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Requestor Name:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.requestorNameRole?.trim() || ctx?.requesterName || '-' },
    { width: 108, text: 'Business Unit / Dept:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: (details.businessUnit?.trim() || '-') + (details.primarySubsidiary ? ' / ' + subsidiaryLine(details) : '') }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Application Name:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.applicationOrServiceName?.trim() || '-' },
    { width: 108, text: 'Target Environment:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: envText }
  ]);
  c.advance(10);

  // Section 2
  c.drawSectionBanner('2. CHANGE OVERVIEW & JUSTIFICATION');
  const catText = recordCategories(details)
    .map(cat => `[${(details.changeCategories || []).indexOf(cat) >= 0 ? 'X' : ' '}] ${cat}`)
    .join('  ');
  const typeText = changeTypes
    .map(ct => `[${details.changeType === ct.key ? 'X' : ' '}] ${ct.templateLabel}`)
    .join('\n');
  const prioText = changeSeverityLevels
    .map(lvl => `[${details.crPriority === lvl ? 'X' : ' '}] ${lvl}`)
    .join('  ');
  const scopeFull = [
    details.scopeOfWork?.trim() || '-',
    details.targetCloudPlatform ? `Target Platform: ${details.targetCloudPlatform}` : '',
    details.cabMeeting?.teamsJoinUrl ? `CAB Teams Link: ${details.cabMeeting.teamsJoinUrl}` : ''
  ].filter(Boolean).join('\n');

  c.drawTableRow([
    { width: 108, text: 'Change Title:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.changeTitle?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Change Description:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.changeDescription?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Category:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: catText }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Type of Change:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: typeText }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Classification Rationale:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.classificationRationale?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Business Justification:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.businessJustification?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Priority:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: prioText }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Scope of Work:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: scopeFull }
  ]);
  c.advance(10);

  // Section 3
  c.drawSectionBanner('3. IMPACT & RISK ASSESSMENT');
  const impText = changeSeverityLevels.map(l => `[${details.impactLevel === l ? 'X' : ' '}] ${l}`).join(' ');
  const rskText = changeSeverityLevels.map(l => `[${details.riskLevel === l ? 'X' : ' '}] ${l}`).join(' ');
  const attachStr = (ctx?.attachments?.length || details.attachedDocuments?.length)
    ? `Attached: ${(ctx?.attachments || details.attachedDocuments || []).join(', ')}`
    : '';
  c.drawTableRow([
    { width: 108, text: 'Impact Level:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: impText },
    { width: 108, text: 'Risk Level:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: rskText }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Tech & Business Risk Assessment:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: [details.riskAssessmentSummary?.trim(), attachStr].filter(Boolean).join('\n') || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Scheduled Downtime:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: `[${details.scheduledDowntime === 'Yes' ? 'X' : ' '}] Yes  [${details.scheduledDowntime === 'No' ? 'X' : ' '}] No` },
    { width: 108, text: 'Expected Duration:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.scheduledDowntime === 'Yes' ? (details.expectedDowntimeDuration?.trim() || 'TBD') : 'None / N/A' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Business / Tech Impact:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.businessTechnicalImpact?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Dependencies:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.dependencies?.trim() || 'None' }
  ]);
  c.advance(10);

  // Section 4
  c.drawSectionBanner('4. IMPLEMENTATION & DEPLOYMENT PLAN');
  c.drawTableRow([
    { width: 108, text: 'Scheduled Date:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.scheduledDate?.trim() || '-' },
    { width: 108, text: 'Estimated Duration:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.estimatedDuration?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Planned Start Time:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.plannedStartTime?.trim() || '-' },
    { width: 108, text: 'Planned End Time:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.plannedEndTime?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Assigned Implementers:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: [details.assignedImplementers?.trim(), details.routedAgentName ? `Assigned Agent: ${details.routedAgentName}` : ''].filter(Boolean).join(' | ') || '-' }
  ]);
  c.advance(6);
  const execSteps = normalizeLineItems(details.executionSteps);
  c.drawLabelHintParagraph(
    'Step-by-Step Execution Plan:',
    'Sequential implementation commands, scripts, services, and verification checks.',
    execSteps.length ? execSteps : ['Execute approved implementation steps.']
  );

  // Section 5
  c.drawSectionBanner('5. TESTING & VERIFICATION PLAN');
  c.drawTableRow([
    { width: 108, text: 'Pre-Deployment Testing:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: [details.preDeploymentTestingSummary?.trim(), attachStr].filter(Boolean).join('\n') || '-' }
  ]);
  c.advance(6);
  const smokeTests = normalizeLineItems(details.postDeploymentSmokeTests);
  c.drawLabelHintParagraph(
    'Post-Deployment Smoke Tests & Validation:',
    'Specific verification checks executed immediately after implementation.',
    smokeTests.length ? smokeTests : ['Confirm post-deployment health checks pass.']
  );

  // Section 6
  c.drawSectionBanner('6. ROLLBACK & RECOVERY PLAN');
  c.drawTableRow([
    { width: 108, text: 'Rollback Triggers:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 396, text: details.rollbackTriggers?.trim() || '-' }
  ]);
  c.drawTableRow([
    { width: 108, text: 'Estimated TTR:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.estimatedTtr?.trim() || '-' },
    { width: 108, text: 'Rollback Owner:', fill: LABEL_BG, bold: true, textColor: LABEL_FG },
    { width: 144, text: details.rollbackOwner?.trim() || '-' }
  ]);
  c.advance(6);
  const rbSteps = normalizeLineItems(details.rollbackSteps);
  c.drawLabelHintParagraph(
    'Step-by-Step Rollback Execution:',
    'Actions required to reverse the change and restore stability.',
    rbSteps.length ? rbSteps : ['Restore previous known good deployment/snapshot.']
  );
  c.drawSignoffBlock(details);

  // Section 7
  c.drawSectionBanner('7. SUBMITTED BY');
  if (office) {
    c.drawTableRow([
      { width: 154, text: office.roleTitle, bold: true },
      { width: 150, text: [office.approverName, office.approverEmail].filter(Boolean).join('\n') },
      { width: 126, text: office.verificationMethod || '-' },
      { width: 74, text: office.decidedAt || '-' }
    ]);
  }
  c.drawSectionBanner('8. APPROVALS & SIGN-OFF');
  c.drawTableRow([
    { width: 102, text: 'Role / Stakeholder', fill: HDR_BG, bold: true, textColor: WHITE },
    { width: 158, text: 'Approver Name', fill: HDR_BG, bold: true, textColor: WHITE },
    { width: 80, text: 'Status', fill: HDR_BG, bold: true, textColor: WHITE },
    { width: 90, text: 'Signature / Audit', fill: HDR_BG, bold: true, textColor: WHITE },
    { width: 74, text: 'Date', fill: HDR_BG, bold: true, textColor: WHITE }
  ]);
  for (const row of approvalRows) {
    const statusText = `[${row.status === 'Approved' ? 'X' : ' '}] Approved\n[${row.status === 'Rejected' ? 'X' : ' '}] Not Approved`;
    const nameText = row.approverEmail ? `${row.approverName}\n(${row.approverEmail})` : row.approverName;
    c.drawTableRow([
      { width: 102, text: row.roleTitle },
      { width: 158, text: nameText },
      { width: 80, text: statusText },
      { width: 90, text: row.verificationMethod || '-' },
      { width: 74, text: row.decidedAt || '-' }
    ]);
  }

  const implementation = implementationRecord(details);
  if (implementation) {
    c.drawSectionBanner('9. IMPLEMENTATION & REVIEW');
    c.drawTableRow([{ width: 504, text: implementation }]);
  }
  const pageStreams = c.finalize();
  const logoBytes = base64ToBytes(PDF_LOGO_RGB_ZLIB_BASE64);

  // Build valid PDF 1.4 object table
  const objects: (string | Uint8Array)[] = [];
  // Obj 1: Catalog
  objects.push('<< /Type /Catalog /Pages 2 0 R >>');
  // Obj 2: Pages (placeholder filled below)
  objects.push('');
  // Obj 3: Font Regular Helvetica
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  // Obj 4: Font Bold Helvetica
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  // Obj 5: Embedded ExampleOrg Logo XObject
  const imgHeader = utf8ToBytes(
    `<< /Type /XObject /Subtype /Image /Width ${PDF_LOGO_WIDTH} /Height ${PDF_LOGO_HEIGHT} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${logoBytes.length} >>\nstream\n`
  );
  const imgFooter = utf8ToBytes('\nendstream');
  const imgObj = new Uint8Array(imgHeader.length + logoBytes.length + imgFooter.length);
  imgObj.set(imgHeader, 0);
  imgObj.set(logoBytes, imgHeader.length);
  imgObj.set(imgFooter, imgHeader.length + logoBytes.length);
  objects.push(imgObj);

  const pageRefs: string[] = [];
  for (const streamStr of pageStreams) {
    // WinAnsi Helvetica expects single-byte text in each page content stream.
    const streamBytes = new Uint8Array(streamStr.length);
    for (let index = 0; index < streamStr.length; index++) streamBytes[index] = streamStr.charCodeAt(index);
    const contentId = objects.length + 1;
    const contentHeader = utf8ToBytes(`<< /Length ${streamBytes.length} >>\nstream\n`);
    const contentFooter = utf8ToBytes('\nendstream');
    const contentObj = new Uint8Array(contentHeader.length + streamBytes.length + contentFooter.length);
    contentObj.set(contentHeader, 0);
    contentObj.set(streamBytes, contentHeader.length);
    contentObj.set(contentFooter, contentHeader.length + streamBytes.length);
    objects.push(contentObj);

    const pageId = objects.length + 1;
    pageRefs.push(`${pageId} 0 R`);
    objects.push(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${PAGE_W} ${PAGE_H}] ` +
      `/Resources << /Font << /F1 3 0 R /F2 4 0 R >> /XObject << /Im1 5 0 R >> >> ` +
      `/Contents ${contentId} 0 R >>`
    );
  }
  objects[1] = `<< /Type /Pages /Kids [${pageRefs.join(' ')}] /Count ${pageRefs.length} >>`;

  const chunks: Uint8Array[] = [utf8ToBytes('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n')];
  const offsets: number[] = [];
  let cursor = chunks[0].length;
  for (let i = 0; i < objects.length; i++) {
    offsets.push(cursor);
    const head = utf8ToBytes(`${i + 1} 0 obj\n`);
    const body = typeof objects[i] === 'string' ? utf8ToBytes(objects[i] as string) : (objects[i] as Uint8Array);
    const tail = utf8ToBytes('\nendobj\n');
    chunks.push(head, body, tail);
    cursor += head.length + body.length + tail.length;
  }

  const xrefStart = cursor;
  let xrefStr = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (const off of offsets) {
    xrefStr += `${('0000000000' + String(off)).slice(-10)} 00000 n \n`;
  }
  xrefStr += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;
  chunks.push(utf8ToBytes(xrefStr));

  const totalLen = chunks.reduce((s, c) => s + c.length, 0);
  const out = new Uint8Array(totalLen);
  let pos = 0;
  for (const ch of chunks) {
    out.set(ch, pos);
    pos += ch.length;
  }
  return out;
}
