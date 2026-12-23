import * as React from 'react';
import {
  DefaultButton,
  PrimaryButton,
  TextField,
  ChoiceGroup,
  IChoiceGroupOption,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Icon
} from '@fluentui/react';
import useHandoffAction from './useHandoffAction';
import {
  AgentTicket,
  DirectoryUser,
  ProductReleaseDisposition,
  TicketService,
  MessageEntry,
  canHandoffToProduct,
  canReturnFromProduct
} from '../../serviceDesk/domain/tickets';
import { PeoplePickerField } from '../../serviceDesk/components/PeoplePickerField';
import { productHandoffSnapshot } from '../../serviceDesk/domain/handoff';
import styles from './ServiceDeskOperations.module.scss';

export interface IProductHandoffProps {
  service: TicketService;
  ticket: AgentTicket;
  currentUserEmail?: string;
  refreshQueue: () => void;
}

export const ProductHandoff: React.FC<IProductHandoffProps> = ({
  service,
  ticket,
  currentUserEmail,
  refreshQueue
}) => {
  const [loading, setLoading] = React.useState<boolean>(true);
  const [noteState, setNoteState] = React.useState<{ ticketId: number; messages: MessageEntry[] }>({ ticketId: ticket.id, messages: [] });
  const handoffInfo = productHandoffSnapshot(ticket, noteState.ticketId === ticket.id ? noteState.messages : []);
  const [isHandoffFormOpen, setIsHandoffFormOpen] = React.useState<boolean>(false);
  const [isReturnFormOpen, setIsReturnFormOpen] = React.useState<boolean>(false);
  const [selectedUser, setSelectedUser] = React.useState<DirectoryUser | undefined>(undefined);
  const [handoffNotes, setHandoffNotes] = React.useState<string>('');
  const [findingsText, setFindingsText] = React.useState<string>('');
  const [releaseDisposition, setReleaseDisposition] = React.useState<ProductReleaseDisposition>('Hotfix');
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
    if (!selectedUser || (!selectedUser.email && !selectedUser.key)) {
      setErrorMessage('Please select a verified product manager or engineer from the directory.');
      return;
    }
    const clean = handoffNotes.trim();
    if (clean.length < 5) {
      setErrorMessage('Please provide technical handoff and reproduction notes (minimum 5 characters).');
      return;
    }

    setErrorMessage(undefined);
    const selected = { ...selectedUser };
    const snapshot = { ...ticket };
    await action.submit(opId => service.handoffToProduct(snapshot, selected, clean, opId), () => {
      setIsHandoffFormOpen(false);
      setHandoffNotes('');
      setSelectedUser(undefined);
    });
  };

  const handleReturnSubmit = async (): Promise<void> => {
    const clean = findingsText.trim();
    if (clean.length < 5) {
      setErrorMessage('Please provide technical findings, root cause, or workaround details (minimum 5 characters).');
      return;
    }

    setErrorMessage(undefined);
    const snapshot = { ...ticket };
    const disposition = releaseDisposition;
    await action.submit(opId => service.returnFromProduct(snapshot, clean, opId, disposition), () => {
      setIsReturnFormOpen(false);
      setFindingsText('');
      setReleaseDisposition('Hotfix');
    });
  };

  if (loading) {
    return (
      <div className={styles.productHandoffContainer}>
        <Spinner size={SpinnerSize.small} label="Checking product investigation status…" />
      </div>
    );
  }

  const canHandoff = canHandoffToProduct(ticket, handoffInfo.state);
  const canReturn = canReturnFromProduct(ticket, currentUserEmail, handoffInfo.state, handoffInfo.assigneeEmail);

  return (
    <div className={styles.productHandoffContainer}>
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

      {/* State: WithProduct */}
      {handoffInfo.state === 'WithProduct' && (
        <div className={styles.productHandoffActiveCard}>
          <div className={styles.productHandoffCardHeader}>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center' }}>
              <div className={styles.productBadgeWithProduct}>
                <Icon iconName="Bug" style={{ marginRight: 6 }} />
                In Investigation with Product Engineering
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
                SLA Paused (Engineering)
              </span>
            </div>
            {handoffInfo.timestamp && (
              <span className={styles.productHandoffTime}>
                Escalated {new Date(handoffInfo.timestamp).toLocaleString()}
              </span>
            )}
          </div>

          <div className={styles.productHandoffDetails}>
            <p>
              <strong>Product Assignee:</strong>{' '}
              {handoffInfo.assigneeName || 'Product Engineer'}{' '}
              {handoffInfo.assigneeEmail ? `(${handoffInfo.assigneeEmail})` : ''}
            </p>
            {handoffInfo.handoffNotes && (
              <div className={styles.productNotesBox}>
                <strong>Handoff & Reproduction Notes:</strong>
                <p>{handoffInfo.handoffNotes}</p>
              </div>
            )}
          </div>

          {canReturn && !isReturnFormOpen && (
            <div style={{ marginTop: 12 }}>
              <PrimaryButton
                text="Return Investigation Findings"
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
              <ChoiceGroup
                label="Release Disposition"
                required
                selectedKey={releaseDisposition}
                options={[
                  { key: 'Hotfix', text: 'Emergency Hotfix / Immediate Patch' },
                  { key: 'ScheduledRelease', text: 'Scheduled Sprint / Release Window' }
                ] as IChoiceGroupOption[]}
                onChange={(_, opt) => {
                  if (opt && (opt.key === 'Hotfix' || opt.key === 'ScheduledRelease')) {
                    setReleaseDisposition(opt.key);
                  }
                }}
                disabled={submitting}
                styles={{ root: { marginBottom: 10 } }}
              />
              <TextField
                label="Technical Findings, Root Cause, or Workaround"
                multiline
                rows={4}
                required
                value={findingsText}
                onChange={(_, val) => setFindingsText(val || '')}
                placeholder="Enter root cause analysis, code fix release version, database patch details, or verified workaround…"
                disabled={submitting}
              />
              <div className={styles.productFormActions}>
                <PrimaryButton
                  text={submitting ? 'Submitting Findings…' : 'Submit Findings to App Support'}
                  disabled={submitting || findingsText.trim().length < 5}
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

      {/* State: Returned */}
      {handoffInfo.state === 'Returned' && (
        <div className={styles.productHandoffReturnedCard}>
          <div className={styles.productHandoffCardHeader}>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, alignItems: 'center' }}>
              <div className={styles.productBadgeReturned}>
                <Icon iconName="CompletedSolid" style={{ marginRight: 6 }} />
                Product Investigation Findings Available
              </div>
              {(() => {
                const disp = ticket.productReleaseDisposition || handoffInfo.releaseDisposition;
                if (!disp) return null;
                const isHotfix = disp === 'Hotfix';
                return (
                  <span
                    style={{
                      display: 'inline-flex',
                      alignItems: 'center',
                      gap: 4,
                      padding: '2px 8px',
                      borderRadius: 999,
                      fontSize: 11,
                      fontWeight: 700,
                      backgroundColor: isHotfix ? '#fee2e2' : '#e0f2fe',
                      color: isHotfix ? '#991b1b' : '#075985',
                      border: `1px solid ${isHotfix ? '#ef4444' : '#0284c7'}`
                    }}
                  >
                    <Icon iconName={isHotfix ? 'LightningBolt' : 'Calendar'} style={{ fontSize: 10 }} />
                    {isHotfix ? 'Emergency Hotfix / Immediate Patch' : 'Scheduled Sprint / Release Window'}
                  </span>
                );
              })()}
            </div>
            {handoffInfo.timestamp && (
              <span className={styles.productHandoffTime}>
                Returned {new Date(handoffInfo.timestamp).toLocaleString()}
              </span>
            )}
          </div>

          <div className={styles.productHandoffDetails}>
            {handoffInfo.assigneeName && (
              <p>
                <strong>Investigated By:</strong> {handoffInfo.assigneeName}{' '}
                {handoffInfo.assigneeEmail ? `(${handoffInfo.assigneeEmail})` : ''}
              </p>
            )}
            {handoffInfo.findings && (
              <div className={styles.productFindingsBox}>
                <strong>Engineering Findings & Recommendations:</strong>
                <p>{handoffInfo.findings}</p>
              </div>
            )}
          </div>

          {canHandoff && !isHandoffFormOpen && (
            <div style={{ marginTop: 12 }}>
              <DefaultButton
                text="Re-escalate to Product"
                iconProps={{ iconName: 'Forward' }}
                onClick={() => {
                  setIsHandoffFormOpen(true);
                  setErrorMessage(undefined);
                }}
              />
            </div>
          )}
        </div>
      )}

      {/* State: None or Re-escalating */}
      {(handoffInfo.state === 'None' || (handoffInfo.state === 'Returned' && isHandoffFormOpen)) && canHandoff && (
        <div className={styles.productHandoffInitialCard}>
          {!isHandoffFormOpen ? (
            <div className={styles.productHandoffTriggerRow}>
              <div>
                <strong>Product Engineering Escalation</strong>
                <p style={{ margin: '4px 0 0', fontSize: 13, color: '#556376' }}>
                  Hand off this issue to a Product Manager or Software Engineer for defect reproduction and root cause analysis.
                </p>
              </div>
              <PrimaryButton
                text="Handoff to Product"
                iconProps={{ iconName: 'People' }}
                onClick={() => {
                  setIsHandoffFormOpen(true);
                  setErrorMessage(undefined);
                }}
              />
            </div>
          ) : (
            <div className={styles.productFormSection}>
              <h4 style={{ margin: '0 0 12px', color: '#003893' }}>
                Handoff Ticket to Product Engineering
              </h4>
              <PeoplePickerField
                label="Product Manager / Software Engineer"
                required
                placeholder="Search tenant directory by name or email…"
                service={service}
                disabled={submitting}
                onChange={user => setSelectedUser(user)}
              />
              <TextField
                label="Technical Handoff & Reproduction Notes"
                multiline
                rows={4}
                required
                value={handoffNotes}
                onChange={(_, val) => setHandoffNotes(val || '')}
                placeholder="Describe bug reproduction steps, affected endpoints, payloads, SQL errors, or platform behavior…"
                disabled={submitting}
              />
              <div className={styles.productFormActions}>
                <PrimaryButton
                  text={submitting ? 'Escalating to Product…' : 'Confirm Product Handoff'}
                  disabled={submitting || !selectedUser || handoffNotes.trim().length < 5}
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

export default ProductHandoff;
