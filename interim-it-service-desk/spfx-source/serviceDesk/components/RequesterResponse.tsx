import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { AssignmentReceipt, RequestSummary, TicketService } from '../domain/tickets';
import useActionReceipt from './useActionReceipt';
import styles from './ServiceDesk.module.scss';

export default function RequesterResponse({ service, ticket, refresh }: {
  service: TicketService; ticket: RequestSummary; refresh: () => Promise<void>;
}): React.ReactElement | undefined {
  const [command, setCommand] = React.useState<{ operationId: string; ticket: RequestSummary; confirm: boolean }>();
  const [receipt, setReceipt] = React.useState<AssignmentReceipt>();
  const [optimisticAction, setOptimisticAction] = React.useState<'Closed' | 'In Progress' | undefined>();
  const [error, setError] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [reopenOpen, setReopenOpen] = React.useState(false);
  const [reopenReason, setReopenReason] = React.useState('');
  const [reopenError, setReopenError] = React.useState('');
  const pirPending = ticket.changeWorkflowStage === 'PIRPending';
  const available = ticket.status === 'Resolved' && !!ticket.version && !optimisticAction;
  const pending = receipt?.state === 'Pending';

  const receiveResponse = React.useCallback(async (result: AssignmentReceipt): Promise<void> => {
    setReceipt(result);
    if (result.state !== 'Pending') {
      setCommand(undefined);
      setOptimisticAction(undefined);
      await refresh();
    }
  }, [refresh]);

  const autoChecksFinished = useActionReceipt(service, receipt, receiveResponse);

  async function respond(confirm: boolean, reason?: string): Promise<void> {
    if (busy || (!available && !command)) return;
    const next = command || { operationId: Guid.newGuid().toString(), ticket, confirm };
    setCommand(next);
    setOptimisticAction(confirm ? 'Closed' : 'In Progress');
    setBusy(true);
    setError('');
    try {
      if (!confirm && reason && next.ticket.officialId) {
        await service.postMessage(next.ticket.officialId, false, `[Reopened by requester] ${reason.trim()}`, Guid.newGuid().toString()).catch(() => undefined);
      }
      const result = pending ? await service.getAssignment(next.operationId) :
        await service.respondToResolution(next.ticket, next.confirm, next.operationId, reason);
      if (!result) throw new Error('Could not read the saved response. Check again.');
      setReceipt(result);
      if (result.state !== 'Pending') {
        setCommand(undefined);
        setOptimisticAction(undefined);
        await refresh();
      }
    } catch (e) {
      setOptimisticAction(undefined);
      setError(e instanceof Error ? e.message : 'Could not confirm your response. Retry the same response.');
    } finally {
      setBusy(false);
    }
  }

  if (!available && !command && !receipt && !error && !optimisticAction) return undefined;
  return <section className={styles.publicThread} aria-label="Respond to resolution">
    {optimisticAction && pending && (
      <div style={{
        padding: '10px 14px',
        backgroundColor: '#f0f9f1',
        border: '1.5px solid #107c10',
        borderRadius: 8,
        display: 'flex',
        alignItems: 'center',
        gap: 10,
        marginBottom: 12
      }}>
        <Spinner size={SpinnerSize.small} />
        <span style={{ fontSize: 13, color: '#107c10', fontWeight: 600 }}>
          {optimisticAction === 'Closed'
            ? '✓ Request confirmed and closed! Finalizing in background…'
            : '🔄 Request reopened! Notifying support agent in background…'}
        </span>
      </div>
    )}
    {receipt && !optimisticAction && <MessageBar messageBarType={pending ? MessageBarType.info : receipt.state === 'Applied' ? MessageBarType.success : MessageBarType.warning}>
      {receipt.message}{pending && (autoChecksFinished ? ' Still synchronizing with SharePoint. Click Check response to verify.' : ' Synchronizing in background…')}
    </MessageBar>}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    {command ? <DefaultButton text={busy ? 'Checking…' : pending && autoChecksFinished ? 'Check response' : 'Retry response'} disabled={busy || (pending && !autoChecksFinished)}
      onClick={() => { respond(command.confirm).catch(() => undefined); }} /> : available && <>
      <p>{pirPending ? 'Governance must complete the post-implementation review before closure.' :
        'Confirm and close this request if the outcome works for you. If you still need help, reopen it.'}</p>
      <PrimaryButton text="Confirm and close" disabled={pirPending || busy || (pending && !autoChecksFinished)}
        styles={{ root: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' }, rootHovered: { backgroundColor: '#d94f00', borderColor: '#d94f00', color: '#ffffff' }, rootPressed: { backgroundColor: '#003893', borderColor: '#003893', color: '#ffffff' } }}
        onClick={() => { respond(true).catch(() => undefined); }} />
      <DefaultButton text="Reopen request" disabled={busy || (pending && !autoChecksFinished)} onClick={() => { setReopenOpen(true); setReopenReason(''); setReopenError(''); }} />
    </>}
    {reopenOpen && (
      <Dialog
        hidden={!reopenOpen}
        onDismiss={() => { if (!busy) setReopenOpen(false); }}
        dialogContentProps={{
          type: DialogType.normal,
          title: `Reopen request ${ticket.ticketNumber}`,
          subText: 'Please describe why this issue is being reopened so the support team can investigate further.'
        }}
      >
        {reopenError && <MessageBar messageBarType={MessageBarType.error}>{reopenError}</MessageBar>}
        <TextField
          label="Reason for reopening"
          required
          multiline
          rows={3}
          maxLength={1000}
          placeholder="e.g. Issue reoccurred, problem is not fully resolved, or error message persists."
          value={reopenReason}
          onChange={(_, val) => { setReopenReason(val || ''); setReopenError(''); }}
        />
        <DialogFooter>
          <PrimaryButton
            text={busy ? 'Reopening…' : 'Reopen request'}
            disabled={busy || reopenReason.trim().length < 5}
            styles={{ root: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' }, rootHovered: { backgroundColor: '#d94f00', borderColor: '#d94f00', color: '#ffffff' } }}
            onClick={() => {
              if (reopenReason.trim().length < 5) {
                setReopenError('Please provide a reason for reopening (at least 5 characters).');
                return;
              }
              const reasonText = reopenReason.trim();
              setReopenOpen(false);
              respond(false, reasonText).catch(() => undefined);
            }}
          />
          <DefaultButton text="Cancel" disabled={busy} onClick={() => setReopenOpen(false)} />
        </DialogFooter>
      </Dialog>
    )}
  </section>;
}
