export const RFC_EVIDENCE_DECISIONS = [
  'Approved',
  'Approved with Conditions',
  'Deferred',
  'Rejected',
  'Cancelled'
] as const;

export type RfcEvidenceDecision = typeof RFC_EVIDENCE_DECISIONS[number];
export type RfcEvidenceEvent = RfcEvidenceDecision | 'Condition' | 'Verified';

export interface RfcEvidenceEntry {
  id: number;
  event: RfcEvidenceEvent;
  eventKey: string;
  recordedAt: string;
  actionId: number;
  operation: string;
  actorId: number;
  recordedBy: string;
  review: string;
  revision: string;
  party: string;
  date: string;
  reference: string;
  detail: string;
}

export interface RawRfcEvidenceRow {
  Id: number;
  Title?: string;
  EventKey?: string;
  Created?: string;
  EvidenceData?: string;
}

const ALL_EVENTS: readonly string[] = [...RFC_EVIDENCE_DECISIONS, 'Condition', 'Verified'];

export function parseEvidenceRow(row: RawRfcEvidenceRow): RfcEvidenceEntry | undefined {
  if (!row || !Number.isInteger(row.Id) || !row.Title || ALL_EVENTS.indexOf(row.Title) < 0) return undefined;
  try {
    const data = JSON.parse(row.EvidenceData || '{}') as Record<string, unknown>;
    return {
      id: row.Id,
      event: row.Title as RfcEvidenceEvent,
      eventKey: String(row.EventKey || ''),
      recordedAt: String(row.Created || ''),
      actionId: Number(data.actionId || 0),
      operation: String(data.operation || ''),
      actorId: Number(data.actorId || 0),
      recordedBy: String(data.recordedBy || ''),
      review: String(data.review || ''),
      revision: String(data.revision || ''),
      party: String(data.party || ''),
      date: String(data.date || ''),
      reference: String(data.reference || ''),
      detail: String(data.detail || '')
    };
  } catch {
    return undefined;
  }
}

export function formatEvidenceMessage(
  event: RfcEvidenceEvent,
  party: string,
  date: string,
  reference: string,
  detail: string
): string {
  const parts = [event, party, date, reference, detail].map(v => String(v || '').trim());
  if (parts.some(p => !p)) {
    throw new Error('All evidence fields are required.');
  }
  if (parts.some(p => p.indexOf('|') >= 0)) {
    throw new Error('Evidence fields cannot contain the "|" character.');
  }
  return parts.join('|');
}

export function openConditionIds(entries: RfcEvidenceEntry[], review?: string): Set<number> {
  const open = new Set<number>();
  if (!review) return open;
  const verified = new Set(entries.filter(row => row.event === 'Verified').map(row => row.party));
  for (const row of entries) {
    if (row.event === 'Condition' && row.review === review && !verified.has(String(row.id))) {
      open.add(row.id);
    }
  }
  return open;
}
