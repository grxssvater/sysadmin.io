import * as React from 'react';
import { Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { AgentTicket, AssignmentReceipt, ResolutionDetails, TicketService, resolutionCodes } from '../domain/tickets';
import useActionReceipt from './useActionReceipt';
import styles from './ServiceDesk.module.scss';

export function ResolutionSummary({ resolutionCode, resolutionNotes, resolvedAt, previous }: ResolutionDetails & { previous?: boolean }): React.ReactElement | null {
  if (!resolutionCode || !resolutionNotes) return null;
  return <section className={styles.publicThread} aria-label={previous ? 'Previous resolution' : 'Resolution'}>
    <h5>{previous ? 'Previous resolution' : 'Resolution'}</h5>
    <p><strong>{resolutionCodes.find(option => option.key === resolutionCode)?.text || resolutionCode}</strong>
      {resolvedAt && <> · <time dateTime={resolvedAt}>{new Date(resolvedAt).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time></>}</p>
    <p className={styles.description}>{resolutionNotes}</p>
  </section>;
}

export default function Resolution({ service, ticket, refreshQueue, onOptimisticResolve, assignmentPending }: {
  service: TicketService;
  ticket: AgentTicket;
  refreshQueue: () => Promise<void>;
  onOptimisticResolve?: (ticketId: number, code: string, notes: string) => void;
  assignmentPending?: boolean;
}): React.ReactElement | null {
  const [outcome, setOutcome] = React.useState('');
  const managed = ticket.changeRequest?.matrixManaged;
  const [code, setCode] = React.useState('');
  const [notes, setNotes] = React.useState('');
  const [command, setCommand] = React.useState<{ operationId: string; ticket: AgentTicket; code: string; notes: string }>();
  const [receipt, setReceipt] = React.useState<AssignmentReceipt>();
  const [optimisticStatus, setOptimisticStatus] = React.useState<'Resolved' | undefined>();
  const [resolvedData, setResolvedData] = React.useState<{ code: string; notes: string; resolvedAt: string } | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const allowed = ticket.isAssignedToMe && !ticket.isOwnRequest;
  const pending = receipt?.state === 'Pending';
  const effectiveStatus = optimisticStatus || ticket.status;
  const showForm = allowed && effectiveStatus !== 'Resolved' && (effectiveStatus === 'Assigned' || effectiveStatus === 'In Progress');

  const receiveResolution = React.useCallback(async (result: AssignmentReceipt): Promise<void> => {
    setReceipt(result);
    if (result.state !== 'Pending') {
      setCommand(undefined);
      setOptimisticStatus(undefined);
      if (result.state === 'Applied' || result.state === 'Stale') {
        setCode('');
        setNotes('');
        await refreshQueue();
      } else if (result.state === 'Rejected') {
        setResolvedData(undefined);
        setError(result.message || 'Action was rejected by server.');
        await refreshQueue();
      }
    }
  }, [refreshQueue]);

  const autoChecksFinished = useActionReceipt(service, receipt, receiveResolution);

  async function submit(event: React.FormEvent): Promise<void> {
    event.preventDefault();
    if (busy || !allowed || (!command && (!showForm || assignmentPending))) return;

    const operationId = Guid.newGuid().toString();
    const next = command || { operationId, ticket, code, notes: managed ? `[${outcome}] ${notes.trim()}` : notes.trim() };
    setCommand(next);
    setBusy(true);
    setError('');

    // Freshservice-style optimistic state transition: update UI instantly (0ms perceived latency)
    setOptimisticStatus('Resolved');
    setResolvedData({ code: next.code, notes: next.notes, resolvedAt: new Date().toISOString() });
    if (onOptimisticResolve) onOptimisticResolve(ticket.id, next.code, next.notes);

    try {
      const result = pending ? await service.getAssignment(next.operationId) :
        await service.resolve(next.ticket, next.code, next.notes, next.operationId);
      if (!result) throw new Error('Could not read the saved action. Check again.');
      setReceipt(result);
      if (result.state !== 'Pending') {
        setCommand(undefined);
        setOptimisticStatus(undefined);
        if (result.state === 'Applied') { setCode(''); setNotes(''); }
        await refreshQueue();
      }
    } catch (e) {
      setOptimisticStatus(undefined);
      setResolvedData(undefined);
      setError(e instanceof Error ? e.message : 'Could not confirm this action. Retry the same action.');
    } finally {
      setBusy(false);
    }
  }

  if (!showForm && !command && !receipt && !ticket.resolutionCode && !resolvedData) return null;
  return <>
    {effectiveStatus === 'Resolved' && pending && (
      <div style={{
        padding: '14px 18px',
        backgroundColor: '#f0fdf4',
        border: '1.5px solid #22c55e',
        borderRadius: 10,
        marginBottom: 16,
        boxShadow: '0 2px 8px rgba(34, 197, 94, 0.1)'
      }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, marginBottom: 8 }}>
          <Spinner size={SpinnerSize.small} />
          <span style={{ fontSize: 14, color: '#15803d', fontWeight: 700 }}>
            ✓ Ticket resolved! Completing resolution and notifying requester in background…
          </span>
        </div>
        <div style={{ fontSize: 13, color: '#166534', marginTop: 4 }}>
          <strong>Resolution Code:</strong> {resolutionCodes.find(o => o.key === (resolvedData?.code || ticket.resolutionCode))?.text || resolvedData?.code || ticket.resolutionCode}
        </div>
        <div style={{ fontSize: 13, color: '#166534', marginTop: 4, whiteSpace: 'pre-wrap' }}>
          <strong>Resolution Notes:</strong> {resolvedData?.notes || ticket.resolutionNotes}
        </div>
      </div>
    )}
    {receipt && !optimisticStatus && (
      <MessageBar messageBarType={pending ? MessageBarType.info : receipt.state === 'Applied' ? MessageBarType.success : MessageBarType.warning}>
        {receipt.message}
        {pending && (autoChecksFinished ? ' Still synchronizing with SharePoint. Click Check action result to verify.' : ' Synchronizing in background…')}
      </MessageBar>
    )}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    {showForm && <form className={styles.messageForm} onSubmit={event => { submit(event).catch(() => undefined); }}>
      {managed && <Dropdown label="Implementation outcome" required selectedKey={outcome} disabled={busy || !!command}
        options={['Implemented','Rolled back'].map(key => ({key,text:key}))}
        onChange={(_,option) => setOutcome(option?.text || '')} />}
      <Dropdown label="Resolution code" placeholder="Choose a code" selectedKey={code || null} required
        options={resolutionCodes} disabled={busy || !!command} onChange={(_, option) => setCode(String(option?.key || ''))} />
      <TextField label="Public resolution notes" description="Explain the outcome. The requester can read these notes."
        multiline rows={3} maxLength={managed ? 3980 : 4000} required value={notes} readOnly={busy || !!command}
        onChange={(_, value) => setNotes(value || '')} />
      <PrimaryButton type="submit" text={busy ? 'Checking…' : pending && autoChecksFinished ? 'Check action result' : command ? 'Retry action' : assignmentPending ? 'Finalizing assignment…' : 'Resolve request'}
        styles={{ root: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' }, rootHovered: { backgroundColor: '#d94f00', borderColor: '#d94f00', color: '#ffffff' }, rootPressed: { backgroundColor: '#003893', borderColor: '#003893', color: '#ffffff' } }}
        disabled={busy || (pending && !autoChecksFinished) || (!command && (!!assignmentPending || !ticket.version || !code || (managed && !outcome) || !notes.trim()))} />
    </form>}
    {effectiveStatus === 'Resolved' && !pending && (
      <ResolutionSummary
        resolutionCode={ticket.resolutionCode || resolvedData?.code}
        resolutionNotes={ticket.resolutionNotes || resolvedData?.notes}
        resolvedAt={ticket.resolvedAt || resolvedData?.resolvedAt}
      />
    )}
    {(ticket.status === 'Assigned' || ticket.status === 'In Progress') && ticket.resolutionCode && (
      <ResolutionSummary {...ticket} previous />
    )}
  </>;
}
