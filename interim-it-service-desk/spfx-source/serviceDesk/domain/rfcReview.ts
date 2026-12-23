import type { AssignmentReceipt, TicketService } from './tickets';
import { requiredNoticeHours, ChangeType, ChangeSeverityLevel } from './changeRequest';
export interface ReviewRecord {
  operation?: string;
  state: 'VerifyRfc' | 'ReturnRfc' | 'ResubmitRfc';
  classification: ChangeType;
  risk: ChangeSeverityLevel;
  recordedAt: string;
  correction: string;
  periods?: {start: string; end: string}[];
  targets?: Record<string, number>;
  holidays?: string[];
  emergencyDays?: number[];
}

export function readReview(raw?: string): ReviewRecord | undefined {
  if (!raw) return undefined;
  try {
    const row: ReviewRecord = JSON.parse(raw);
    if (['VerifyRfc', 'ReturnRfc', 'ResubmitRfc'].indexOf(row.state) >= 0 &&
      typeof row.correction === 'string' && Number.isFinite(Date.parse(row.recordedAt))) return row;
  } catch { return undefined; }
}

const DAY = 86400000;
const WAT = 3600000;

export function approvalDeadline(row: ReviewRecord): string | undefined {
  const days = row.targets?.[row.risk];
  if (!days || days < 1 || days > 30 || row.state !== 'VerifyRfc' || row.classification !== 'Normal') return undefined;
  let remaining = days * DAY;
  // Count whole Lagos working dates, preserving the time of day across weekends and returns.
  const advance = (start: number, stop: number): number => {
    let at = start + WAT;
    for (let i = 0; i < 365 && at < stop + WAT && remaining > 0; i++) {
      const date = new Date(at);
      const next = Math.min(stop + WAT, (Math.floor(at / DAY) + 1) * DAY);
      const working = date.getUTCDay() !== 0 && date.getUTCDay() !== 6 &&
        (row.holidays || []).indexOf(date.toISOString().slice(0,10)) < 0;
      if (working && remaining < next - at) return at + remaining - WAT;
      if (working) remaining -= next - at;
      at = next;
    }
    return at - WAT;
  };
  for (const period of row.periods || []) {
    const end = Date.parse(period.end);
    const reached = advance(Date.parse(period.start), end);
    if (reached < end || remaining === 0) return new Date(reached).toISOString();
  }
  const start = Date.parse(row.recordedAt);
  const due = advance(start, start + 365 * DAY);
  if (due >= start + 365 * DAY) return undefined;
  const result = new Date(due + WAT);
  for (let i = 0; i < 365 && (result.getUTCDay() === 0 || result.getUTCDay() === 6 ||
    (row.holidays || []).indexOf(result.toISOString().slice(0,10)) >= 0); i++) result.setUTCDate(result.getUTCDate()+1);
  return new Date(result.getTime() - WAT).toISOString();
}

export function reviewPeriod(row: ReviewRecord): string {
  if (row.state !== 'VerifyRfc' && row.periods?.length) return 'Approval clock paused until completeness is confirmed again.';
  if (row.state !== 'VerifyRfc') return 'Review clock has not started.';
  if (row.classification === 'Emergency') return 'Emergency procedure applies. No routine review period.';
  if (row.classification === 'Standard') return 'Check the approved catalogue entry. No exemption granted here.';
  if (row.risk === 'Critical') return 'Expedited review. The CAB Chair and senior authority set the decision deadline.';
  const deadline = approvalDeadline(row);
  if (deadline) return 'Decision target: ' + new Date(deadline).toLocaleString('en-NG', {timeZone:'Africa/Lagos'}) + ' WAT.';
  const hours = requiredNoticeHours(row.classification, row.risk);
  if (!hours) return 'Confirm the applicable review period with Governance.';
  const end = new Date(Date.parse(row.recordedAt) + hours * 3600000);
  return hours + ' calendar hours of review. Minimum period ends ' + end.toLocaleString() + ' (local time).';
}

// Poll only the operation already accepted by SharePoint. Never replay a stale command.
export async function waitForReviewResult(service: Pick<TicketService, 'getAssignment'>,
  initial: AssignmentReceipt, delay: (ms: number) => Promise<void> = ms => new Promise(resolve => window.setTimeout(resolve, ms))
): Promise<AssignmentReceipt> {
  for (let n = 0; n < 24 && initial.state === 'Pending'; n++) {
    await delay(5000);
    const receipt = await service.getAssignment(initial.operationId);
    if (receipt?.operationId === initial.operationId && receipt.state !== 'Pending') return receipt;
  }
  return initial;
}
