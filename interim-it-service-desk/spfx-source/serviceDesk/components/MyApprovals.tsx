import TicketRow from './TicketRow';
import TicketAttachments from './TicketAttachments';
import ApplicationSupportSummary from './ApplicationSupportSummary';
import ChangeRequestSummary from './ChangeRequestSummary';
import ChangeTriageDispatchPanel from '../../serviceDeskOperations/components/ChangeTriageDispatchPanel';
import HROnboardingSummary from './HROnboardingSummary';
import CloudProvisioningSummary from './CloudProvisioningSummary';
import * as React from 'react';
import { DefaultButton, Icon, MessageBar, MessageBarType, PrimaryButton, SearchBox, Shimmer } from '@fluentui/react';
import { affectedAudienceLabel, ApprovalItem, TicketService } from '../domain/tickets';
import styles from './ServiceDesk.module.scss';
import HardwareSummary from './HardwareSummary';
import SoftwareSummary from './SoftwareSummary';
import M365Summary from './M365Summary';
import AccessSummary from './AccessSummary';
import UserAdminSummary from './UserAdminSummary';
import NetworkSummary from './NetworkSummary';

export default function MyApprovals({ service, currentUserEmail }: { service: TicketService; currentUserEmail?: string }): React.ReactElement {
  const [isAdmin, setIsAdmin] = React.useState(false);
  React.useEffect(() => {
    service.isAdminUser?.().then(setIsAdmin).catch(() => setIsAdmin(false));
  }, [service]);
  const [items, setItems] = React.useState<ApprovalItem[]>([]);
  const [statusFilter, setStatusFilter] = React.useState<'pending' | 'decided' | 'all'>('pending');
  const [limit, setLimit] = React.useState(100);
  const [busy, setBusy] = React.useState(true);
  const [error, setError] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [selectedId, setSelectedId] = React.useState<number>();
  const [urlActionTriggered, setUrlActionTriggered] = React.useState<string | null>(null);

  const load = React.useCallback(async (fetchLimit: number = limit): Promise<void> => {
    setBusy(true);
    setError('');
    try {
      const latest = await service.getApprovals('all', fetchLimit);
      setItems(latest);
    } catch (e) {
      setItems([]);
      setError(e instanceof Error ? e.message : 'Could not load your approvals.');
    } finally {
      setBusy(false);
    }
  }, [service, limit]);

  React.useEffect(() => { load(limit).catch(() => undefined); }, [load, limit]);

  React.useEffect(() => {
    if (items.length > 0 && !selectedId) {
      const params = new URLSearchParams(window.location.search);
      const ticketParam = params.get('ticket');
      const actionParam = params.get('action');
      if (ticketParam && /^[1-9][0-9]{0,9}$/.test(ticketParam)) {
        const id = Number(ticketParam);
        if (id <= 2147483647) {
          const match = items.find(i => i.id === id);
          if (match) {
            setSelectedId(id);
            if (actionParam === 'approve' || actionParam === 'reject') {
              setUrlActionTriggered(actionParam);
            }
          }
        }
      }
    }
  }, [items, selectedId]);

  const selected = items.find(i => i.id === selectedId);

  const pendingItems = items.filter(i => i.status === 'Pending Approval');
  const decidedItems = items.filter(i => i.status !== 'Pending Approval' || !!i.approvalDecision);

  const filtered = items.filter(i => {
    const matchesSearch = `${i.ticketNumber} ${i.subject} ${i.requesterName || ''} ${i.categoryCode} ${i.approvalDecision || ''}`.toLowerCase().includes(query.toLowerCase());
    if (!matchesSearch) return false;
    if (statusFilter === 'pending') return i.status === 'Pending Approval';
    if (statusFilter === 'decided') return i.status !== 'Pending Approval' || !!i.approvalDecision;
    return true;
  });

  const details = selected && <>
    {urlActionTriggered && (
      <MessageBar
        messageBarType={MessageBarType.info}
        style={{ marginBottom: 12 }}
      >
        <strong>Microsoft Teams & Outlook:</strong> Request approvals are processed exclusively through Microsoft Teams (Approvals app) and Outlook Actionable Messages. Please confirm your decision directly in Teams or Outlook.
      </MessageBar>
    )}
    {selected.status === 'Pending Approval' && selected.nativeApprovalState === 'Waiting' && (
      <MessageBar messageBarType={MessageBarType.info} style={{ marginBottom: 12 }}>
        <strong>Microsoft Approvals:</strong> An actionable approval notification was dispatched to your Outlook inbox and Microsoft Teams Approvals app.
      </MessageBar>
    )}
    {selected.status !== 'Pending Approval' && (
      <div style={{
        margin: '16px 0',
        padding: 14,
        background: selected.approvalDecision === 'Rejected' || selected.status === 'Rejected' ? '#fdf3f4' : '#f0f9f1',
        border: `1.5px solid ${selected.approvalDecision === 'Rejected' || selected.status === 'Rejected' ? '#d13438' : '#107c10'}`,
        borderRadius: 10
      }}>
        <h4 style={{ margin: '0 0 8px', color: selected.approvalDecision === 'Rejected' || selected.status === 'Rejected' ? '#a80000' : '#107c10' }}>
          Decision: {selected.approvalDecision || (selected.status === 'Rejected' ? 'Rejected' : 'Approved')}
        </h4>
        <p style={{ margin: '0 0 4px', fontSize: 13 }}>
          <strong>Decided by:</strong> {selected.approverName || selected.approverEmail || selected.managerEmail || 'Authorized Line Manager'}
        </p>
        {selected.approvedAt && (
          <p style={{ margin: '0 0 4px', fontSize: 13 }}>
            <strong>Decided at:</strong> {new Date(selected.approvedAt).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}
          </p>
        )}
        <p style={{ margin: '0 0 4px', fontSize: 13 }}>
          <strong>Decision Channel:</strong> {selected.nativeApprovalState === 'Applied' ? 'Microsoft Approvals (Teams / Outlook Actionable Message)' : 'Service Desk Portal'}
        </p>
        {selected.approvalNotes && (
          <p style={{ margin: '8px 0 0', fontSize: 13, background: 'rgba(255,255,255,0.7)', padding: 8, borderRadius: 6 }}>
            <strong>Decision Notes:</strong> {selected.approvalNotes}
          </p>
        )}
      </div>
    )}
    <h4>{selected.ticketNumber}: {selected.subject}</h4>
    <p>
      <strong>Requester:</strong> {selected.requesterName || 'Unknown'} ({selected.requesterEmail || 'No email'})
    </p>
    {selected.onBehalfOf && (
      <p>
        <strong>Raised on behalf of:</strong> {selected.onBehalfOf}
      </p>
    )}
    <p>
      <strong>Impact:</strong> {selected.reportedImpact} · <strong>Urgency:</strong> {selected.urgency} · <strong>Category:</strong> {selected.categoryCode}
      {selected.requestType && <> · <strong>Type:</strong> {selected.requestType}</>}
    </p>
    {selected.changeRequestRef && (
      <p>
        <strong>Change request ref (RFC):</strong> {selected.changeRequestRef}
      </p>
    )}
    {affectedAudienceLabel(selected.affectedAudience) && <p><strong>Who is affected?</strong> {affectedAudienceLabel(selected.affectedAudience)}</p>}
    <p className={styles.description}>{selected.description}</p>
    <HardwareSummary {...selected} />
    <SoftwareSummary {...selected} />
    <M365Summary {...selected} />
    <AccessSummary {...selected} />
    <UserAdminSummary {...selected} />
    <NetworkSummary {...selected} />
    <ApplicationSupportSummary {...selected} />
    <ChangeRequestSummary {...selected} />
    <HROnboardingSummary {...selected} />
    <CloudProvisioningSummary {...selected} />
    <TicketAttachments key={`attachments-${selected.id}`} service={service} ticketId={selected.id} allowUpload={false} />
    <ChangeTriageDispatchPanel
      key={`change-dispatch-${selected.id}`}
      service={service}
      ticket={selected}
      currentUserEmail={currentUserEmail}
      onUpdated={() => load(limit)}
    />

    {selected.status === 'Pending Approval' ? (
      selected.approvalNeedsReview ? (
        <MessageBar messageBarType={MessageBarType.warning}>
          This request started under the previous procurement workflow. Ask the service desk to review its approval history.
        </MessageBar>
      ) : (
        <div style={{
          marginTop: 16,
          padding: 16,
          background: '#f8f9fa',
          border: '1.5px solid #003893',
          borderRadius: 10
        }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 8 }}>
            <span style={{ fontSize: 18 }} role="img" aria-label="Inbox">📩</span>
            <strong style={{ fontSize: 14, color: '#003893' }}>
              Action Required in Microsoft Teams or Outlook
            </strong>
          </div>
          <p style={{ margin: '0 0 12px', fontSize: 13, color: '#323130', lineHeight: 1.5 }}>
            Approvals for ExampleOrg service requests are processed exclusively through <strong>Microsoft Teams (Approvals app)</strong> and <strong>Outlook Actionable Messages</strong>.
            Please submit your <strong>Approve</strong> or <strong>Reject</strong> decision directly in Teams or Outlook.
          </p>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10 }}>
            <PrimaryButton
              text="Open Teams Approvals"
              iconProps={{ iconName: 'TeamsLogo' }}
              href="https://tenant.example.invalid/_#/approvals"
              target="_blank"
              styles={{ root: { backgroundColor: '#464775', borderColor: '#464775' } }}
            />
            <DefaultButton
              text="Open Outlook Inbox"
              iconProps={{ iconName: 'Mail' }}
              href="https://tenant.example.invalid/mail/"
              target="_blank"
            />
          </div>
        </div>
      )
    ) : (
      <p style={{ marginTop: 12, fontSize: 13, color: '#605e5c' }}>
        <strong>Current Request Lifecycle Status:</strong> {selected.status}
      </p>
    )}
  </>;

  return (
    <div>
      <div className={styles.requestTools}>
        <SearchBox
          ariaLabel="Search approval requests"
          placeholder="Search reference, subject, requester or decision"
          value={query}
          onChange={(_, value) => setQuery(value || '')}
        />
        <DefaultButton text="Refresh approvals" disabled={busy} onClick={() => { load(limit).catch(() => undefined); }} />
      </div>

      <div style={{ display: 'flex', gap: 8, margin: '12px 0 16px', flexWrap: 'wrap' }}>
        <DefaultButton
          text={`Awaiting Decision (${pendingItems.length})`}
          onClick={() => setStatusFilter('pending')}
          styles={{
            root: {
              borderRadius: 20,
              fontWeight: 600,
              fontSize: 13,
              borderColor: statusFilter === 'pending' ? '#f05a00' : '#d2d0ce',
              backgroundColor: statusFilter === 'pending' ? '#fdf0e8' : '#ffffff',
              color: statusFilter === 'pending' ? '#d94f00' : '#323130'
            }
          }}
        />
        <DefaultButton
          text={`Approval History (${decidedItems.length})`}
          onClick={() => setStatusFilter('decided')}
          styles={{
            root: {
              borderRadius: 20,
              fontWeight: 600,
              fontSize: 13,
              borderColor: statusFilter === 'decided' ? '#003893' : '#d2d0ce',
              backgroundColor: statusFilter === 'decided' ? '#eef4ff' : '#ffffff',
              color: statusFilter === 'decided' ? '#003893' : '#323130'
            }
          }}
        />
        <DefaultButton
          text={`All (${items.length})`}
          onClick={() => setStatusFilter('all')}
          styles={{
            root: {
              borderRadius: 20,
              fontWeight: 600,
              fontSize: 13,
              borderColor: statusFilter === 'all' ? '#201f1e' : '#d2d0ce',
              backgroundColor: statusFilter === 'all' ? '#edebe9' : '#ffffff',
              color: statusFilter === 'all' ? '#201f1e' : '#323130'
            }
          }}
        />
      </div>

      {isAdmin && (
        <MessageBar messageBarType={MessageBarType.info} style={{ marginBottom: 12 }}>
          <strong>Administrator Visibility:</strong> Displaying organization-wide approvals across all departments and managers with unrestricted access.
        </MessageBar>
      )}

      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      {busy && !items.length ? (
        <div aria-label="Loading approvals" aria-busy="true">
          <Shimmer /><Shimmer /><Shimmer />
        </div>
      ) : (!error || items.length > 0) && (
        <>
          <p className={styles.welcome}>
            {statusFilter === 'decided'
              ? 'Recorded past approval and rejection decisions.'
              : statusFilter === 'all'
              ? 'All assigned approval requests and historical decisions.'
              : 'Requests submitted by your team members awaiting your line-manager approval.'}
          </p>
          {!filtered.length ? (
            <div className={styles.emptyStateContainer} role="status">
              <div className={styles.emptyStateIconCircle}>
                <Icon
                  iconName={statusFilter === 'pending' ? 'CompletedSolid' : 'CheckList'}
                  styles={{ root: { fontSize: 28, color: statusFilter === 'pending' ? '#107c10' : '#003893' } }}
                />
              </div>
              <h4>
                {items.length
                  ? 'No matching approvals found'
                  : statusFilter === 'decided'
                  ? 'No approval history on record'
                  : 'All caught up! Zero approvals pending'}
              </h4>
              <p>
                {items.length
                  ? `We couldn't find any approvals matching "${query}". Try adjusting your keywords.`
                  : statusFilter === 'decided'
                  ? 'Historical approval and rejection decisions will be recorded here for compliance and audit.'
                  : 'Great job! There are currently no pending employee requests awaiting your line-manager sign-off.'}
              </p>
              {query && (
                <DefaultButton
                  text="Clear search"
                  iconProps={{ iconName: 'ClearFilter' }}
                  onClick={() => setQuery('')}
                  styles={{ root: { marginTop: 8, borderRadius: 20 } }}
                />
              )}
            </div>
          ) : (
            <>
              <ul className={styles.requestList}>
                {filtered.map(item => (
                  <TicketRow key={item.id} title={`${item.ticketNumber} · ${item.subject}`}
                    expanded={item.id === selectedId} closeDisabled={busy}
                    onToggle={() => { setSelectedId(id => id === item.id ? undefined : item.id); }}
                    summary={<div className={styles.metaBadges}>
                      <span className={styles.requesterBadge}>From: {item.requesterName || item.requesterEmail || 'Requester'}</span>
                      <span className={styles.categoryBadge}>{item.categoryCode}</span>
                      {item.status === 'Pending Approval' ? (
                        <span style={{ padding: '2px 8px', borderRadius: 12, fontSize: 11, fontWeight: 600, background: '#fff4ce', color: '#795b00' }}>
                          Awaiting Decision
                        </span>
                      ) : item.approvalDecision === 'Approved' || item.status !== 'Rejected' ? (
                        <span style={{ padding: '2px 8px', borderRadius: 12, fontSize: 11, fontWeight: 600, background: '#dff6dd', color: '#107c10' }}>
                          Approved
                        </span>
                      ) : (
                        <span style={{ padding: '2px 8px', borderRadius: 12, fontSize: 11, fontWeight: 600, background: '#fde7e9', color: '#a80000' }}>
                          Rejected
                        </span>
                      )}
                      {item.status === 'Pending Approval' && item.nativeApprovalState === 'Waiting' && (
                        <span style={{ padding: '2px 8px', borderRadius: 12, fontSize: 11, fontWeight: 500, background: '#edebe9', color: '#323130' }}>
                          Teams / Outlook Sent
                        </span>
                      )}
                      {item.nativeApprovalState === 'Applied' && (
                        <span style={{ padding: '2px 8px', borderRadius: 12, fontSize: 11, fontWeight: 500, background: '#edebe9', color: '#323130' }}>
                          via Teams / Outlook
                        </span>
                      )}
                      <time dateTime={item.created} className={styles.timestamp}>{new Date(item.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time>
                    </div>}>
                    {item.id === selectedId && details}
                  </TicketRow>
                ))}
              </ul>
              {items.length >= limit && (
                <div style={{ textAlign: 'center', margin: '20px 0 10px' }}>
                  <DefaultButton
                    text={`View more approvals (+100) — Loaded ${items.length}`}
                    iconProps={{ iconName: 'ChevronDown' }}
                    disabled={busy}
                    onClick={() => setLimit(l => l + 100)}
                    styles={{
                      root: {
                        borderRadius: 20,
                        padding: '8px 24px',
                        fontWeight: 600,
                        borderColor: '#003893',
                        color: '#003893'
                      }
                    }}
                  />
                </div>
              )}
            </>
          )}
        </>
      )}

    </div>
  );
}
