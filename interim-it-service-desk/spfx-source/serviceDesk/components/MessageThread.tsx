import useActionReceipt from './useActionReceipt';
import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Shimmer, TextField } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { AssignmentReceipt, MessageEntry, TicketService } from '../domain/tickets';
import { exportUpdatesToCsv, downloadCsv } from '../domain/export';
import { CANNED_MACROS, interpolateMacro, IMacroContext } from '../domain/cannedResponses';
import styles from './ServiceDesk.module.scss';

export interface IMessageThreadProps {
  service: TicketService;
  ticketId: number;
  internal?: boolean;
  allowPost: boolean;
  macroContext?: IMacroContext;
}

export default function MessageThread({
  service,
  ticketId,
  internal = false,
  allowPost,
  macroContext
}: IMessageThreadProps): React.ReactElement {
  const [entries, setEntries] = React.useState<MessageEntry[]>([]);
  const [busy, setBusy] = React.useState(true);
  const [saving, setSaving] = React.useState(false);
  const [error, setError] = React.useState('');
  const [text, setText] = React.useState('');
  const [lastText, setLastText] = React.useState('');
  const [operationId, setOperationId] = React.useState(() => Guid.newGuid().toString());
  const [uncertain, setUncertain] = React.useState(false);
  const [receipt, setReceipt] = React.useState<AssignmentReceipt>();
  const receiptOperation = receipt?.operationId;
  const receiveUpdate = React.useCallback(async (result: AssignmentReceipt): Promise<void> => {
    setReceipt(current => current?.operationId === result.operationId ? result : current);
    if (result.state === 'Applied') {
      try { setEntries(await service.getMessages(ticketId, internal)); }
      catch { setError('The update was posted. Refresh the thread to load it.'); }
    }
  }, [service, ticketId, internal]);
  const automaticChecksFinished = useActionReceipt(service, receipt, receiveUpdate);
  const load = React.useCallback(async (): Promise<void> => {
    setBusy(true); setError('');
    try {
      const rows = await service.getMessages(ticketId, internal);
      setEntries(rows);
      if (receiptOperation) {
        const result = await service.getAssignment(receiptOperation);
        if (result) setReceipt(result);
      }
    } catch (e) { setEntries([]); setError(e instanceof Error ? e.message : 'Could not load these updates.'); }
    finally { setBusy(false); }
  }, [service, ticketId, internal, receiptOperation]);
  React.useEffect(() => { load().catch(() => undefined); }, [load]);
  const post = async (event: React.FormEvent): Promise<void> => {
    event.preventDefault();
    if (saving || !allowPost || receipt?.state === 'Pending' || !text.trim()) return;
    const submittedText = text.trim();
    // Freshservice-style instant optimistic message display (0ms perceived latency)
    const optimisticEntry: MessageEntry = {
      id: -Date.now(),
      sourceActionId: 0,
      text: submittedText,
      actorName: 'You',
      occurredAt: new Date().toISOString()
    };
    setEntries(prev => [...prev, optimisticEntry]);
    setText('');
    setSaving(true);
    setError('');
    try {
      const saved = await service.postMessage(ticketId, internal, submittedText, operationId);
      setReceipt(saved);
      setLastText(submittedText);
      setOperationId(Guid.newGuid().toString());
      setUncertain(false);
    } catch (e) {
      setEntries(prev => prev.filter(entry => entry.id !== optimisticEntry.id));
      setText(submittedText);
      setUncertain(true);
      setError(e instanceof Error ? e.message : 'Save not confirmed. Retry this update before navigating away.');
    } finally {
      setSaving(false);
    }
  };
  return <section className={internal ? styles.internalThread : styles.publicThread} aria-label={internal ? 'Internal notes' : 'Public updates'}>
    <div className={styles.threadHeading}>
      <h5>{internal ? 'Internal notes' : 'Public updates'}</h5>
      <div style={{ display: 'flex', gap: '8px' }}>
        {entries.length > 0 && <DefaultButton text={internal ? 'Export notes' : 'Export updates'} disabled={busy || saving} onClick={() => {
          const csv = exportUpdatesToCsv(entries.map(e => ({
            ticketId,
            updateType: internal ? 'InternalNote' : 'PublicUpdate',
            actor: e.actorName,
            occurredAt: e.occurredAt,
            messageText: e.text
          })));
          downloadCsv(`ticket-${ticketId}-${internal ? 'internal-notes' : 'public-updates'}-${new Date().toISOString().slice(0, 10)}.csv`, csv);
        }} />}
        <DefaultButton iconProps={{ iconName: 'Refresh' }} text={internal ? 'Refresh notes' : 'Refresh updates'} disabled={busy || saving} onClick={() => { load().catch(() => undefined); }} />
      </div>
    </div>
    <p className={styles.welcome}>{internal ? 'Support staff only. These notes are not part of the requester conversation.' : 'Visible to the requester and authorised support team.'}</p>
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    {receipt && <MessageBar messageBarType={receipt.state === 'Applied' ? MessageBarType.success : receipt.state === 'Pending' ? MessageBarType.info : MessageBarType.warning}>
      {receipt.message}{receipt.state === 'Pending' ? (automaticChecksFinished ? ' Refresh this thread to check again.' : ' Checking for the result…') : ''}
      {receipt.state !== 'Applied' && lastText && <p className={styles.description}>{lastText}</p>}
    </MessageBar>}
    {busy ? <div aria-busy="true" aria-label="Loading updates"><Shimmer /><Shimmer /></div> : !error && <>
      {!entries.length ? <p>{internal ? 'No internal notes yet.' : 'No public updates yet.'}</p> : <ol className={styles.messageList}>
        {entries.map(entry => <li key={entry.id}><p className={styles.messageMeta}><strong>{entry.actorName}</strong> · <time dateTime={entry.occurredAt}>{new Date(entry.occurredAt).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time></p><p className={styles.description}>{entry.text}</p></li>)}
      </ol>}
      {entries.length === 100 && <p className={styles.welcome}>Showing the latest 100 updates.</p>}
    </>}
    {allowPost ? <form onSubmit={event => { post(event).catch(() => undefined); }} className={styles.messageForm}>
      {!internal && (
        <div className={styles.macroChipsBar} role="group" aria-label="Quick response macros">
          <span className={styles.macroChipsLabel}>⚡ Quick Macros:</span>
          {CANNED_MACROS.map(macro => (
            <button
              key={macro.id}
              type="button"
              className={styles.macroChip}
              onClick={() => setText(interpolateMacro(macro.template, macroContext))}
              title={macro.template}
            >
              {macro.title}
            </button>
          ))}
        </div>
      )}
      <TextField label={internal ? 'Add an internal note' : 'Add a public update'} description={internal ? 'Keep investigation and staff discussion here.' : 'Ask a question or share progress with the requester and support team.'}
        multiline rows={3} maxLength={4000} required value={text} readOnly={uncertain} disabled={saving} onChange={(_, value) => setText(value || '')} />
      {uncertain && <p role="status">Keep this thread open. Retry uses the same operation to avoid posting twice.</p>}
      <PrimaryButton type="submit" text={saving ? 'Saving…' : uncertain ? 'Retry this update' : internal ? 'Save internal note' : 'Post public update'} disabled={saving || receipt?.state === 'Pending' || (!uncertain && !text.trim())}
        styles={{ root: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' }, rootHovered: { backgroundColor: '#d94f00', borderColor: '#d94f00', color: '#ffffff' }, rootPressed: { backgroundColor: '#003893', borderColor: '#003893', color: '#ffffff' }, rootDisabled: { backgroundColor: '#f3f2f1', borderColor: '#c8c6c4', color: '#605e5c' } }} />
    </form> : <p className={styles.welcome}>{internal ? 'Internal posting is unavailable for your own request or its current status.' : 'This conversation is read-only in the current request status.'}</p>}
  </section>;
}
