import * as React from 'react';
import { DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, TextField } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { TicketService } from '../../serviceDesk/domain/tickets';
import { readReview } from '../../serviceDesk/domain/rfcReview';
import {
  formatEvidenceMessage,
  openConditionIds,
  RFC_EVIDENCE_DECISIONS,
  RfcEvidenceEntry,
  RfcEvidenceEvent
} from '../../serviceDesk/domain/rfcEvidence';

interface Props {
  service: TicketService;
  id: number;
  version?: string;
  status: string;
  rfcReview?: string;
  refresh: () => Promise<void>;
}

const EVENT_OPTIONS: { key: RfcEvidenceEvent; text: string }[] = [
  ...RFC_EVIDENCE_DECISIONS.map(d => ({ key: d as RfcEvidenceEvent, text: d })),
  { key: 'Condition', text: 'Condition' }
];

export default function RfcEvidencePanel(props: Props): React.ReactElement {
  const { service, id, version, status, rfcReview } = props;
  const review = readReview(rfcReview);
  const canRecord = review?.state === 'VerifyRfc' && status === 'Pending Approval' && Boolean(version) && Boolean(service.recordRfcEvidence);

  const [entries, setEntries] = React.useState<RfcEvidenceEntry[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [loadError, setLoadError] = React.useState('');

  const [eventType, setEventType] = React.useState<RfcEvidenceEvent>('Approved');
  const [party, setParty] = React.useState('');
  const [date, setDate] = React.useState(() => new Date().toISOString().slice(0, 10));
  const [reference, setReference] = React.useState('');
  const [detail, setDetail] = React.useState('');

  const [selection, setVerifyTarget] = React.useState<RfcEvidenceEntry | undefined>(undefined);
  const [verifyDate, setVerifyDate] = React.useState(() => new Date().toISOString().slice(0, 10));
  const [verifyRef, setVerifyRef] = React.useState('');
  const [verifyDetail, setVerifyDetail] = React.useState('');

  const [busy, setBusy] = React.useState(false);
  const [feedback, setFeedback] = React.useState('');
  const [error, setError] = React.useState(false);

  const loadEntries = React.useCallback(async () => {
    if (!service.getRfcEvidence) return;
    setLoading(true);
    setLoadError('');
    try {
      const rows = await service.getRfcEvidence(id);
      setEntries(rows);
    } catch (e) {
      setLoadError(e instanceof Error ? e.message : 'Unable to load the Governance evidence register.');
    } finally {
      setLoading(false);
    }
  }, [service, id]);

  React.useEffect(() => {
    loadEntries().catch(() => undefined);
  }, [loadEntries, version, rfcReview]);

  const open = openConditionIds(entries, review?.operation);
  const verifyTarget = selection && open.has(selection.id) && !loading && !loadError ? selection : undefined;

  const submit = async (
    event: RfcEvidenceEvent,
    p: string,
    d: string,
    r: string,
    det: string,
    onSuccess: () => void
  ): Promise<void> => {
    if (!canRecord || !version || !service.recordRfcEvidence) return;
    if (event === 'Verified' && (!verifyTarget || String(verifyTarget.id) !== p)) return;
    setBusy(true);
    setError(false);
    setFeedback('Recording evidence…');
    try {
      const msg = formatEvidenceMessage(event, p, d, r, det);
      const op = Guid.newGuid().toString();
      let receipt = await service.recordRfcEvidence(id, version, msg, op);
      for (let attempt = 0; attempt < 8 && receipt.state === 'Pending'; attempt++) {
        await new Promise<void>(resolve => window.setTimeout(resolve, 2000));
        receipt = await service.getAssignment(op) || receipt;
      }
      setError(receipt.state === 'Rejected' || receipt.state === 'Stale');
      setFeedback(receipt.state === 'Pending' ? 'Saved for processing. Refresh to confirm the entry.' : receipt.message);
      if (receipt.state === 'Applied') {
        onSuccess();
      }
      await loadEntries();
      await props.refresh();
    } catch (e) {
      setError(true);
      setFeedback(e instanceof Error ? e.message : 'Refresh to confirm the evidence entry.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <section aria-label="Governance evidence register" style={{ marginTop: 12, marginBottom: 16, padding: 12, background: '#ffffff', border: '1px solid #cbd5e1', borderRadius: 6 }}>
      <h4 style={{ margin: '0 0 6px', color: '#003366' }}>Governance evidence register (restricted)</h4>
      <p style={{ margin: '0 0 8px', fontSize: 12, color: '#475569' }}>
        Entries are stored in the restricted Governance register separately from requester-visible ticket fields. Recording a decision or condition does not approve or route the change.
      </p>
      {loadError && <MessageBar messageBarType={MessageBarType.error}>{loadError}</MessageBar>}
      {feedback && <MessageBar messageBarType={error ? MessageBarType.error : MessageBarType.info}>{feedback}</MessageBar>}

      {loading ? (
        <p style={{ fontSize: 12 }}>Loading evidence entries…</p>
      ) : entries.length === 0 ? (
        <p style={{ fontSize: 12, color: '#64748b' }}>No Governance evidence entries recorded yet.</p>
      ) : (
        <div style={{ display: 'grid', gap: 6, marginBottom: 10 }}>
          {entries.map(entry => {
            const isUnverifiedCondition = open.has(entry.id);
            return (
              <div key={entry.id} style={{ padding: 8, border: '1px solid #e2e8f0', borderRadius: 4, fontSize: 12, background: '#f8fafc' }}>
                <div>
                  <strong>{entry.event}</strong>
                  {entry.review !== review?.operation && ' · Outside current review'}
                  {entry.event === 'Verified' ? ` (Condition #${entry.party})` : ` · ${entry.party}`}
                  {' · '}<span>{entry.date}</span>
                  {' · '}<span>Ref: {entry.reference}</span>
                </div>
                <div style={{ marginTop: 2 }}>{entry.detail}</div>
                <div style={{ marginTop: 2, fontSize: 11, color: '#64748b' }}>
                  Recorded by {entry.recordedBy || `User #${entry.actorId}`}
                  {entry.recordedAt ? ` on ${new Date(entry.recordedAt).toLocaleString()}` : ''}
                </div>
                {isUnverifiedCondition && canRecord && (
                  <div style={{ marginTop: 6 }}>
                    <DefaultButton
                      text="Verify condition"
                      disabled={busy}
                      onClick={() => {
                        setVerifyTarget(entry);
                        setVerifyRef('');
                        setVerifyDetail('');
                      }}
                    />
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      {verifyTarget && canRecord && (
        <div style={{ padding: 10, marginBottom: 10, border: '1px solid #0284c7', borderRadius: 4, background: '#f0f9ff', display: 'grid', gap: 8 }}>
          <strong style={{ fontSize: 12 }}>Verify Condition #{verifyTarget.id}: {verifyTarget.detail}</strong>
          <TextField label="Verification date" value={verifyDate} onChange={(_, v) => setVerifyDate(v || '')} />
          <TextField label="Evidence reference" value={verifyRef} onChange={(_, v) => setVerifyRef(v || '')} />
          <TextField label="Verification summary" multiline value={verifyDetail} onChange={(_, v) => setVerifyDetail(v || '')} />
          <div style={{ display: 'flex', gap: 8 }}>
            <PrimaryButton
              text="Record verification"
              disabled={busy || !verifyDate.trim() || !verifyRef.trim() || !verifyDetail.trim()}
              onClick={() => {
                submit('Verified', String(verifyTarget.id), verifyDate, verifyRef, verifyDetail, () => {
                  setVerifyTarget(undefined);
                  setVerifyRef('');
                  setVerifyDetail('');
                }).catch(() => setError(true));
              }}
            />
            <DefaultButton text="Cancel" disabled={busy} onClick={() => setVerifyTarget(undefined)} />
          </div>
        </div>
      )}

      {canRecord ? (
        <div style={{ display: 'grid', gap: 8, marginTop: 8 }}>
          <Dropdown
            label="Record decision or condition"
            selectedKey={eventType}
            options={EVENT_OPTIONS}
            onChange={(_, opt) => { if (opt) setEventType(opt.key as RfcEvidenceEvent); }}
          />
          <TextField label={eventType === 'Condition' ? 'Responsible party' : 'Approving authority / CAB'} value={party} onChange={(_, v) => setParty(v || '')} />
          <TextField label="Date (YYYY-MM-DD)" value={date} onChange={(_, v) => setDate(v || '')} />
          <TextField label="Supporting evidence reference" value={reference} onChange={(_, v) => setReference(v || '')} />
          <TextField label="Decision or condition detail" multiline maxLength={1000} value={detail} onChange={(_, v) => setDetail(v || '')} />
          <div>
            <PrimaryButton
              text="Record evidence"
              disabled={busy || !party.trim() || !date.trim() || !reference.trim() || !detail.trim()}
              onClick={() => {
                submit(eventType, party, date, reference, detail, () => {
                  setParty('');
                  setReference('');
                  setDetail('');
                }).catch(() => setError(true));
              }}
            />
          </div>
        </div>
      ) : (
        <p style={{ fontSize: 12, color: '#64748b', margin: 0 }}>
          Confirm completeness review while the change is Pending Approval to record Governance evidence.
        </p>
      )}
    </section>
  );
}
