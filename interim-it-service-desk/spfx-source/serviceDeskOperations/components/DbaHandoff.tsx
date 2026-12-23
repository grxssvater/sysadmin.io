import * as React from 'react';
import {
  DefaultButton,
  PrimaryButton,
  TextField,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Icon
} from '@fluentui/react';
import useHandoffAction from './useHandoffAction';
import {
  AgentTicket,
  TicketService,
  MessageEntry,
  canHandoffToDba,
  canReturnFromDba
} from '../../serviceDesk/domain/tickets';
import { dbaHandoffSnapshot } from '../../serviceDesk/domain/handoff';
import styles from './ServiceDeskOperations.module.scss';

export interface IDbaHandoffProps {
  service: TicketService;
  ticket: AgentTicket;
  refreshQueue: () => void;
}

export const DbaHandoff: React.FC<IDbaHandoffProps> = ({
  service,
  ticket,
  refreshQueue
}) => {
  const [loading, setLoading] = React.useState<boolean>(true);
  const [noteState, setNoteState] = React.useState<{ ticketId: number; messages: MessageEntry[] }>({ ticketId: ticket.id, messages: [] });
  const dbaInfo = dbaHandoffSnapshot(ticket, noteState.ticketId === ticket.id ? noteState.messages : []);
  const [isHandoffFormOpen, setIsHandoffFormOpen] = React.useState<boolean>(false);
  const [isReturnFormOpen, setIsReturnFormOpen] = React.useState<boolean>(false);
  const [scriptPurpose, setScriptPurpose] = React.useState<string>('');
  const [targetDatabase, setTargetDatabase] = React.useState<string>('');
  const [rollbackVerification, setRollbackVerification] = React.useState<string>('');
  const [executionNotes, setExecutionNotes] = React.useState<string>('');
  const action = useHandoffAction(service, ticket.id, refreshQueue);
  const submitting = action.locked;
  const [errorMessage, setErrorMessage] = React.useState<string | undefined>(undefined);

  React.useEffect(() => {
    let cancelled = false;
    setLoading(true);
    service.getMessages(ticket.id, true).then(messages => {
      if (!cancelled) setNoteState({ ticketId: ticket.id, messages });
    }).catch(() => {
      if (!cancelled) setNoteState({ ticketId: ticket.id, messages: [] });
    }).then(() => { if (!cancelled) setLoading(false); }).catch(() => undefined);
    return () => { cancelled = true; };
  }, [service, ticket]);

  const handleHandoffSubmit = async (): Promise<void> => {
    if (!service.handoffToDba) {
      setErrorMessage('DBA SQL handoff is not supported by the active service adapter.');
      return;
    }
    const cleanPurpose = scriptPurpose.trim();
    const cleanTarget = targetDatabase.trim();
    const cleanRollback = rollbackVerification.trim();
    if (cleanPurpose.length < 5) {
      setErrorMessage('Enter the SQL script purpose and expected outcome (minimum 5 characters).');
      return;
    }
    if (!cleanTarget) {
      setErrorMessage('Specify the target database, instance, or schema.');
      return;
    }
    if (cleanRollback.length < 5) {
      setErrorMessage('Provide rollback or backup verification notes (minimum 5 characters).');
      return;
    }

    const composedNotes = `Target DB / Schema: ${cleanTarget}\nScript Purpose: ${cleanPurpose}\nRollback / Backup Verification: ${cleanRollback}`;

    setErrorMessage(undefined);
    const snapshot = { ...ticket };
    const save = service.handoffToDba.bind(service);
    await action.submit(opId => save(snapshot, composedNotes, opId), () => {
      setIsHandoffFormOpen(false);
      setScriptPurpose('');
      setTargetDatabase('');
      setRollbackVerification('');
    });
  };

  const handleReturnSubmit = async (): Promise<void> => {
    if (!service.returnFromDba) {
      setErrorMessage('Returning DBA execution outcome is not supported by the active service adapter.');
      return;
    }
    const clean = executionNotes.trim();
    if (clean.length < 5) {
      setErrorMessage('Provide SQL execution outcome, rows affected, or verification evidence (minimum 5 characters).');
      return;
    }

    setErrorMessage(undefined);
    const snapshot = { ...ticket };
    const save = service.returnFromDba.bind(service);
    await action.submit(opId => save(snapshot, clean, opId), () => {
      setIsReturnFormOpen(false);
      setExecutionNotes('');
    });
  };

  if (loading) {
    return (
      <div className={styles.productHandoffContainer}>
        <Spinner size={SpinnerSize.small} label="Checking DBA SQL handoff status..." />
      </div>
    );
  }

  const effectiveState = dbaInfo.state !== 'None' ? dbaInfo.state : (ticket.dbaHandoffState || 'None');
  const canHandoff = canHandoffToDba(ticket, effectiveState);
  const canReturn = canReturnFromDba(ticket, effectiveState);

  return (
    <div className={styles.productHandoffContainer} style={{ marginTop: 14 }}>
      {action.receipt && <MessageBar messageBarType={action.receipt.state === 'Applied' ? MessageBarType.success : action.receipt.state === 'Pending' ? MessageBarType.info : MessageBarType.warning}>
        {action.receipt.state === 'Applied' ? 'Handoff action confirmed. ' : ''}
        {action.receipt.state === 'Pending'
          ? (action.checksFinished ? 'Saved, awaiting confirmation. Check the handoff result again.' : 'Saved, awaiting confirmation. Checking for the result…')
          : action.receipt.message}
      </MessageBar>}
      {action.receipt?.relatedUpdates && action.receipt.relatedUpdates.state !== 'Applied' && <MessageBar messageBarType={action.receipt.relatedUpdates.state === 'Failed' ? MessageBarType.warning : MessageBarType.info}>
        {action.receipt.relatedUpdates.message}
      </MessageBar>}
      {action.error && <MessageBar messageBarType={MessageBarType.error}>{action.error}</MessageBar>}
      {action.canCheck && <DefaultButton text={action.busy ? 'Checking…' : action.receipt ? 'Check handoff result' : 'Retry saved handoff'} disabled={action.busy}
        onClick={() => { action.check().catch(() => undefined); }} />}
      {errorMessage && (
        <MessageBar
          messageBarType={MessageBarType.error}
          onDismiss={() => setErrorMessage(undefined)}
          style={{ marginBottom: 12 }}
        >
          {errorMessage}
        </MessageBar>
      )}

      {/* State: WithDba */}
      {effectiveState === 'WithDba' && (
        <div className={styles.productHandoffActiveCard}>
          <div className={styles.productHandoffCardHeader}>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center' }}>
              <div className={styles.productBadgeWithProduct}>
                <Icon iconName="Database" style={{ marginRight: 6 }} />
                Pending SQL Execution with SD Database Administration
              </div>
              <span
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: 4,
                  padding: '2px 8px',
                  borderRadius: 999,
                  fontSize: 11,
                  fontWeight: 700,
                  backgroundColor: '#fef3c7',
                  color: '#92400e',
                  border: '1px solid #f59e0b'
                }}
              >
                <Icon iconName="Pause" style={{ fontSize: 10 }} />
                Application Support SLA Paused
              </span>
            </div>
            {dbaInfo.timestamp && (
              <span className={styles.productHandoffTime}>
                Handed off {new Date(dbaInfo.timestamp).toLocaleString()}
              </span>
            )}
          </div>

          <div className={styles.productHandoffDetails}>
            <p>
              <strong>Assigned Queue:</strong> SD Database Administration (<code>operator@example.com</code>)
            </p>
            {dbaInfo.scriptNotes && (
              <div className={styles.productNotesBox}>
                <strong>SQL Script &amp; Rollback Verification Notes:</strong>
                <p style={{ whiteSpace: 'pre-wrap' }}>{dbaInfo.scriptNotes}</p>
              </div>
            )}
          </div>

          {canReturn && !isReturnFormOpen && (
            <div style={{ marginTop: 12 }}>
              <PrimaryButton
                text="Submit DBA Execution Outcome"
                iconProps={{ iconName: 'CheckMark' }}
                onClick={() => {
                  setIsReturnFormOpen(true);
                  setErrorMessage(undefined);
                }}
              />
            </div>
          )}

          {isReturnFormOpen && (
            <div className={styles.productFormSection}>
              <TextField
                label="DBA Execution Outcome & Verification Notes"
                multiline
                rows={4}
                required
                value={executionNotes}
                onChange={(_, val) => setExecutionNotes(val || '')}
                placeholder="Record execution timestamp, target instance, rows affected, verification checks, and rollback readiness..."
                disabled={submitting}
              />
              <div className={styles.productFormActions}>
                <PrimaryButton
                  text={submitting ? 'Recording Outcome...' : 'Confirm DBA Execution Completed'}
                  disabled={submitting || executionNotes.trim().length < 5}
                  onClick={() => { handleReturnSubmit().catch(() => undefined); }}
                />
                <DefaultButton
                  text="Cancel"
                  disabled={submitting}
                  onClick={() => {
                    setIsReturnFormOpen(false);
                    setErrorMessage(undefined);
                  }}
                />
              </div>
            </div>
          )}
        </div>
      )}

      {/* State: Completed */}
      {effectiveState === 'Completed' && (
        <div className={styles.productHandoffReturnedCard}>
          <div className={styles.productHandoffCardHeader}>
            <div className={styles.productBadgeReturned}>
              <Icon iconName="CompletedSolid" style={{ marginRight: 6 }} />
              DBA SQL Execution Completed
            </div>
            {dbaInfo.timestamp && (
              <span className={styles.productHandoffTime}>
                Completed {new Date(dbaInfo.timestamp).toLocaleString()}
              </span>
            )}
          </div>

          <div className={styles.productHandoffDetails}>
            {dbaInfo.actorName && (
              <p>
                <strong>Executed / Recorded By:</strong> {dbaInfo.actorName}
              </p>
            )}
            {dbaInfo.executionNotes && (
              <div className={styles.productFindingsBox}>
                <strong>DBA Execution Outcome:</strong>
                <p style={{ whiteSpace: 'pre-wrap' }}>{dbaInfo.executionNotes}</p>
              </div>
            )}
          </div>

          {canHandoff && !isHandoffFormOpen && (
            <div style={{ marginTop: 12 }}>
              <DefaultButton
                text="Escalate Follow-up SQL to DBA"
                iconProps={{ iconName: 'Database' }}
                onClick={() => {
                  setIsHandoffFormOpen(true);
                  setErrorMessage(undefined);
                }}
              />
            </div>
          )}
        </div>
      )}

      {/* State: None or Follow-up escalation */}
      {(effectiveState === 'None' || (effectiveState === 'Completed' && isHandoffFormOpen)) && canHandoff && (
        <div className={styles.productHandoffInitialCard}>
          {!isHandoffFormOpen ? (
            <div className={styles.productHandoffTriggerRow}>
              <div>
                <strong>Dedicated DBA SQL Script Execution Handoff</strong>
                <p style={{ margin: '4px 0 0', fontSize: 13, color: '#556376' }}>
                  Route privileged SQL script execution or data patching to SD Database Administration (operator@example.com). Application Support SLA pauses while DBA executes.
                </p>
              </div>
              <PrimaryButton
                text="Handoff SQL to DBA"
                iconProps={{ iconName: 'Database' }}
                onClick={() => {
                  setIsHandoffFormOpen(true);
                  setErrorMessage(undefined);
                }}
              />
            </div>
          ) : (
            <div className={styles.productFormSection}>
              <h4 style={{ margin: '0 0 12px', color: '#003893' }}>
                Escalate SQL Script Execution to DBA
              </h4>
              <TextField
                label="Target Database / Instance / Schema"
                required
                value={targetDatabase}
                onChange={(_, val) => setTargetDatabase(val || '')}
                placeholder="e.g. prod-corebanking-db01 / schema: ledger"
                disabled={submitting}
              />
              <TextField
                label="Script Purpose & Execution Details"
                multiline
                rows={3}
                required
                value={scriptPurpose}
                onChange={(_, val) => setScriptPurpose(val || '')}
                placeholder="Describe the SQL patch, attached script filename, expected row impact, and execution order..."
                disabled={submitting}
              />
              <TextField
                label="Rollback & Backup Verification Notes"
                multiline
                rows={2}
                required
                value={rollbackVerification}
                onChange={(_, val) => setRollbackVerification(val || '')}
                placeholder="Confirm pre-execution backup/snapshot check and exact rollback SQL or restore procedure..."
                disabled={submitting}
              />
              <div className={styles.productFormActions}>
                <PrimaryButton
                  text={submitting ? 'Routing to DBA...' : 'Confirm DBA SQL Handoff'}
                  disabled={submitting || !targetDatabase.trim() || scriptPurpose.trim().length < 5 || rollbackVerification.trim().length < 5}
                  onClick={() => { handleHandoffSubmit().catch(() => undefined); }}
                />
                <DefaultButton
                  text="Cancel"
                  disabled={submitting}
                  onClick={() => {
                    setIsHandoffFormOpen(false);
                    setErrorMessage(undefined);
                  }}
                />
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

export default DbaHandoff;
