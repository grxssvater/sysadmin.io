import * as React from 'react';
import { DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { AgentTicket, AssignmentReceipt, Impact, TicketService } from '../domain/tickets';
import useActionReceipt from './useActionReceipt';
import styles from './ServiceDesk.module.scss';

interface AssessmentCommand {
  operationId: string;
  ticket: AgentTicket;
  impact: Impact;
  reason: string;
}

export default function ImpactAssessment({ service, ticket, refreshQueue }: {
  service: TicketService; ticket: AgentTicket; refreshQueue: () => Promise<void>;
}): React.ReactElement {
  const [impact, setImpact] = React.useState<Impact>();
  const [reason, setReason] = React.useState('');
  const [command, setCommand] = React.useState<AssessmentCommand>();
  const [receipt, setReceipt] = React.useState<AssignmentReceipt>();
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const current = ticket.assessedImpact || ticket.reportedImpact;
  const allowed = ticket.isAssignedToMe && !ticket.isOwnRequest && ['Assigned', 'In Progress'].indexOf(ticket.status) >= 0;
  const pending = receipt?.state === 'Pending';

  const receiveAssessment = React.useCallback(async (result: AssignmentReceipt): Promise<void> => {
    setReceipt(result);
    if (result.state !== 'Pending') {
      setCommand(undefined);
      if (result.state === 'Applied') { setImpact(undefined); setReason(''); }
      await refreshQueue();
    }
  }, [refreshQueue]);

  const autoChecksFinished = useActionReceipt(service, receipt, receiveAssessment);

  async function run(event: React.FormEvent): Promise<void> {
    event.preventDefault();
    if (busy || !allowed || !impact) return;
    const next = command || { operationId: Guid.newGuid().toString(), ticket, impact, reason };
    setCommand(next);
    setBusy(true);
    setError('');
    try {
      const result = pending
        ? await service.getAssignment(next.operationId)
        : await service.reassessImpact(next.ticket, next.impact, next.reason, next.operationId);
      if (!result) throw new Error('The saved action could not be read. Check the result again.');
      setReceipt(result);
      if (result.state !== 'Pending') {
        setCommand(undefined);
        if (result.state === 'Applied') { setImpact(undefined); setReason(''); }
        await refreshQueue();
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not confirm this reassessment. Retry the same action.');
    } finally {
      setBusy(false);
    }
  }

  return <section className={styles.publicThread} aria-label="Impact assessment">
    <h5>Impact assessment</h5>
    <p>Reported impact: <strong>{ticket.reportedImpact}</strong> · Current impact: <strong>{current}</strong> · Urgency: <strong>{ticket.urgency}</strong></p>
    {pending && impact && (
      <div style={{
        padding: '8px 12px',
        backgroundColor: '#eff6fc',
        border: '1px solid #003893',
        borderRadius: 8,
        display: 'flex',
        alignItems: 'center',
        gap: 8,
        marginBottom: 10
      }}>
        <Spinner size={SpinnerSize.small} />
        <span style={{ fontSize: 12, color: '#003893', fontWeight: 600 }}>
          ⚡ Reassessing impact to {impact}… Synchronizing with SharePoint in background.
        </span>
      </div>
    )}
    {receipt && !pending && <MessageBar messageBarType={receipt.state === 'Applied' ? MessageBarType.success : MessageBarType.warning}>
      {receipt.message}
    </MessageBar>}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    {allowed && <form className={styles.messageForm} onSubmit={event => { run(event).catch(() => undefined); }}>
      <Dropdown label="Reassess impact" placeholder="Choose impact" selectedKey={impact || null} required disabled={busy || !!command}
        options={(['High', 'Medium', 'Low'] as Impact[]).map(value => ({ key: value, text: value }))}
        onChange={(_, option) => setImpact(option?.key as Impact | undefined)} />
      <TextField label="Reason for reassessment" description="Record what changed in scope. The reason is kept in the action history."
        multiline rows={2} maxLength={500} required value={reason} readOnly={busy || !!command}
        onChange={(_, value) => setReason(value || '')} />
      <PrimaryButton type="submit" text={busy ? 'Checking…' : pending && autoChecksFinished ? 'Check reassessment' : command ? 'Retry reassessment' : 'Save reassessment'}
        styles={{ root: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' }, rootHovered: { backgroundColor: '#d94f00', borderColor: '#d94f00', color: '#ffffff' }, rootPressed: { backgroundColor: '#003893', borderColor: '#003893', color: '#ffffff' }, rootDisabled: { backgroundColor: '#f3f2f1', borderColor: '#c8c6c4', color: '#605e5c' } }}
        disabled={busy || (pending && !autoChecksFinished) || (!command && (!impact || impact === current || !reason.trim() || !ticket.version))} />
      {receipt && !pending && <DefaultButton text="Dismiss reassessment result" onClick={() => setReceipt(undefined)} />}
    </form>}
  </section>;
}
