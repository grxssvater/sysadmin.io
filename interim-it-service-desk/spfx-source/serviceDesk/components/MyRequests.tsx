import { retrospectiveOutcome } from '../domain/changeRequest';
import RfcReview from './RfcReview';
import TicketAttachments from './TicketAttachments';
import TicketLifecycleStepper from './TicketLifecycleStepper';
import ApplicationSupportSummary from './ApplicationSupportSummary';
import ChangeRequestSummary from './ChangeRequestSummary';
import HROnboardingSummary from './HROnboardingSummary';
import CloudProvisioningSummary from './CloudProvisioningSummary';
import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, Dropdown, Icon, MessageBar, MessageBarType, Pivot, PivotItem, PrimaryButton, SearchBox, Spinner, TextField } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { affectedAudienceLabel, canCancelRequest, RequestSummary, TicketService } from '../domain/tickets';
import { exportTicketsToCsv, downloadCsv } from '../domain/export';
import styles from './ServiceDesk.module.scss';
import { ResolutionSummary } from './Resolution';
import RequesterResponse from './RequesterResponse';
import HardwareSummary from './HardwareSummary';
import DataHandlingSummary from './DataHandlingSummary';
import { parseDataHandlingFromDescription } from '../domain/dataHandling';
import SoftwareSummary from './SoftwareSummary';
import M365Summary from './M365Summary';
import AccessSummary from './AccessSummary';
import UserAdminSummary from './UserAdminSummary';
import NetworkSummary from './NetworkSummary';
import MessageThread from './MessageThread';

function getStatusClass(status: string): string {
  switch (status) {
    case 'New': return styles.status_New;
    case 'Assigned': return styles.status_Assigned;
    case 'In Progress': return styles.status_InProgress;
    case 'Pending Approval': return styles.status_PendingApproval;
    case 'Resolved': return styles.status_Resolved;
    case 'Closed': return styles.status_Closed;
    default: return '';
  }
}

function getPriorityClass(priority?: string): string {
  switch (priority) {
    case 'P1': return styles.priority_P1;
    case 'P2': return styles.priority_P2;
    case 'P3': return styles.priority_P3;
    case 'P4': return styles.priority_P4;
    default: return '';
  }
}

export default function MyRequests({ service, revision, requestId, initialStatusFilter }: { service: TicketService; revision: number; requestId?: number; initialStatusFilter?: string }): React.ReactElement {
  const [items, setItems] = React.useState<RequestSummary[]>([]);
  const [pendingFiles, setPendingFiles] = React.useState<Record<number, boolean>>({});
  const trackFile = React.useCallback((id: number, pending: boolean): void => {
    setPendingFiles(current => ({ ...current, [id]: pending }));
  }, []);
  const [busy, setBusy] = React.useState(true);
  const [error, setError] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [status, setStatus] = React.useState(initialStatusFilter || '');
  const [detailTab, setDetailTab] = React.useState<'details' | 'resolution' | 'history'>('details');
  const [selectedId, setSelectedId] = React.useState(requestId);
  const [cancelTarget, setCancelTarget] = React.useState<RequestSummary>();
  const [cancelReason, setCancelReason] = React.useState('');
  const [cancelling, setCancelling] = React.useState(false);
  const [cancelError, setCancelError] = React.useState('');

  const load = React.useCallback(async (): Promise<void> => {
    setBusy(true); setError('');
    try {
      const latest = await service.getMyRequests();
      setItems(latest);
      setStatus(current => current && !latest.some(i => i.status === current) ? '' : current);
    }
    catch (e) { setError(e instanceof Error ? e.message : 'Could not load your requests.'); }
    finally { setBusy(false); }
  }, [service]);

  const handleCancel = async (): Promise<void> => {
    if (!cancelTarget || !cancelReason.trim()) return;
    setCancelling(true);
    setCancelError('');
    try {
      await service.cancelTicket(cancelTarget, cancelReason, Guid.newGuid().toString());
      setCancelTarget(undefined);
      setCancelReason('');
      await load();
    } catch (e) {
      setCancelError(e instanceof Error ? e.message : 'Could not cancel the request.');
    } finally {
      setCancelling(false);
    }
  };
  React.useEffect(() => { load().catch(() => undefined); }, [load, revision]);
  React.useEffect(() => { if (requestId) { setSelectedId(requestId); setDetailTab('details'); } }, [requestId]);
  React.useEffect(() => { if (initialStatusFilter !== undefined) setStatus(initialStatusFilter); }, [initialStatusFilter]);
  React.useEffect(() => {
    if (!selectedId) return undefined;
    const interval = setInterval(() => { load().catch(() => undefined); }, 25000);
    const onFocus = (): void => { load().catch(() => undefined); };
    window.addEventListener('focus', onFocus);
    return () => {
      clearInterval(interval);
      window.removeEventListener('focus', onFocus);
    };
  }, [selectedId, load]);
  const selected = items.find(i => i.id === selectedId);
  const intervention = retrospectiveOutcome(selected);
  const filtered = items.filter(i => (!status || i.status === status) && `${i.ticketNumber} ${i.subject}`.toLowerCase().includes(query.toLowerCase()));
  const details = selected && <>
    <div className={styles.ticketDetailHeader}>
      <h4>{selected.ticketNumber}: {selected.subject}</h4>
      <div className={styles.ticketDetailBadges}>
        <span className={`${styles.statusBadge} ${getStatusClass(selected.status)}`}>{selected.status}</span>
        {selected.priority && <span className={`${styles.priorityBadge} ${getPriorityClass(selected.priority)}`}>{selected.priority}</span>}
        <span className={styles.categoryBadge}>{selected.categoryCode}</span>
      </div>
    </div>

    {/* Visual Lifecycle Progress Stepper */}
    <TicketLifecycleStepper
      retrospective={!!intervention}
      status={selected.status}
      priority={selected.priority}
      created={selected.created}
      assignedToName={selected.assignedToName}
      managerEmail={selected.managerEmail}
      categoryCode={selected.categoryCode}
      appRequestType={selected.appRequestType}
      appFeature={selected.appFeature}
      productHandoffState={selected.productHandoffState}
      dbaHandoffState={selected.dbaHandoffState}
      productReleaseDisposition={selected.productReleaseDisposition}
      slaPausedTotalSeconds={selected.slaPausedTotalSeconds}
    />

    <Pivot
      aria-label="Ticket detail sections"
      selectedKey={detailTab}
      onLinkClick={item => item && setDetailTab((item.props.itemKey as 'details' | 'resolution' | 'history') || 'details')}
      styles={{ root: { marginTop: 12, marginBottom: 14, borderBottom: '1px solid #e2e8f0' } }}
    >
      <PivotItem headerText="Details" itemKey="details" itemIcon="Info" />
      <PivotItem headerText="Resolution" itemKey="resolution" itemIcon="CheckMark" />
      <PivotItem headerText="History" itemKey="history" itemIcon="History" />
    </Pivot>

    {detailTab === 'details' && <>
      <div className={styles.requesterContextCard}>
        <div className={styles.requesterContextGrid}>
          <div>
            <span className={styles.contextLabel}>Assigned Agent</span>
            <span className={styles.contextValue}>{selected.assignedToName || 'Unassigned (In Queue)'}</span>
          </div>
          <div>
            <span className={styles.contextLabel}>Reported Impact</span>
            <span className={styles.contextValue}>{selected.reportedImpact}</span>
          </div>
          <div>
            <span className={styles.contextLabel}>Urgency</span>
            <span className={styles.contextValue}>{selected.urgency}</span>
          </div>
          {affectedAudienceLabel(selected.affectedAudience) && (
            <div>
              <span className={styles.contextLabel}>Who is Affected</span>
              <span className={styles.contextValue}>{affectedAudienceLabel(selected.affectedAudience)}</span>
            </div>
          )}
          {selected.requestType && (
            <div>
              <span className={styles.contextLabel}>Request Type</span>
              <span className={styles.contextValue}>{selected.requestType}</span>
            </div>
          )}
          {selected.changeRequestRef && (
            <div>
              <span className={styles.contextLabel}>RFC Reference</span>
              <span className={styles.contextValue}>{selected.changeRequestRef}</span>
            </div>
          )}
          {selected.onBehalfOf && (
            <div>
              <span className={styles.contextLabel}>On Behalf Of</span>
              <span className={styles.contextValue}>{selected.onBehalfOf}</span>
            </div>
          )}
        </div>
      </div>

      {canCancelRequest(selected) && (
        <div style={{ marginTop: 12, marginBottom: 12 }}>
          <DefaultButton
            text="Cancel request"
            iconProps={{ iconName: 'Cancel' }}
            style={{ borderColor: '#a80000', color: '#a80000' }}
            onClick={() => { setCancelTarget(selected); setCancelReason(''); setCancelError(''); }}
          />
        </div>
      )}
      <p className={styles.description}>{selected.description}</p>
      <HardwareSummary {...selected} />
      {selected.categoryCode === 'DATAHANDLING' && parseDataHandlingFromDescription(selected.description) && (
        <DataHandlingSummary details={parseDataHandlingFromDescription(selected.description)!} />
      )}
      <SoftwareSummary {...selected} />
      <M365Summary {...selected} />
      <AccessSummary {...selected} />
      <UserAdminSummary {...selected} />
      <NetworkSummary {...selected} />
      <ApplicationSupportSummary {...selected} />
      <ChangeRequestSummary {...selected} />
      <HROnboardingSummary {...selected} />
      <CloudProvisioningSummary {...selected} />
      {!selected.officialId && <p>Attachments will be available after routing. Use Refresh to check.</p>}
      {selected.officialId && selected.rfcReview && selected.status === 'Pending Approval' &&
        <RfcReview key={selected.officialId} service={service} id={selected.officialId} version={selected.version}
          raw={selected.rfcReview} refresh={load} awaitingAttachment={busy || !!pendingFiles[selected.officialId]} />}
      {selected.officialId && <TicketAttachments key={`attachments-${selected.officialId}`} service={service} ticketId={selected.officialId}
        onPending={selected.rfcReview ? trackFile : undefined} onAccepted={selected.rfcReview ? load : undefined}
        allowUpload={['Pending Approval','New','Assigned','In Progress'].indexOf(selected.status) >= 0} />}
      {selected.officialId && <MessageThread key={`public-${selected.officialId}`} service={service} ticketId={selected.officialId} allowPost={['New','Assigned','In Progress'].indexOf(selected.status) >= 0} />}
    </>}

    {detailTab === 'resolution' && (
      <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
        {selected.status !== 'Resolved' && selected.status !== 'Closed' && !selected.resolutionNotes ? (
          <MessageBar messageBarType={MessageBarType.info}>
            No resolution has been posted yet. Current ticket status is <strong>{selected.status}</strong>.
          </MessageBar>
        ) : (
          <ResolutionSummary {...selected}
            resolutionCode={intervention ? 'Emergency intervention (retrospective only)' : selected.resolutionCode}
            resolutionNotes={intervention || selected.resolutionNotes} previous={selected.status === 'In Progress'} />
        )}
        {selected.officialId && <RequesterResponse key={selected.officialId} service={service} ticket={selected} refresh={load} />}
      </div>
    )}

    {detailTab === 'history' && (
      <div className={styles.historyTimeline} role="list" aria-label="Ticket lifecycle history">
        <div className={styles.historyTimelineItem} role="listitem">
          <strong>Request Created</strong>
          <time dateTime={selected.created}>{new Date(selected.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time>
          <p>Submitted under {selected.categoryCode}{selected.requestType ? ` (${selected.requestType})` : ''}.</p>
        </div>
        {selected.assignedToName && (
          <div className={styles.historyTimelineItem} role="listitem">
            <strong>Assigned to Support Agent</strong>
            <p>Assigned to {selected.assignedToName}.</p>
          </div>
        )}
        <div className={styles.historyTimelineItem} role="listitem">
          <strong>Current Lifecycle State: {selected.status}</strong>
          <p>{selected.priority ? `Priority: ${selected.priority}` : 'Standard triage'}.</p>
        </div>
        {selected.resolvedAt && (
          <div className={styles.historyTimelineItem} role="listitem">
            <strong>Resolution Posted</strong>
            <time dateTime={selected.resolvedAt}>{new Date(selected.resolvedAt).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time>
            {selected.resolutionCode && <p>Code: {selected.resolutionCode}</p>}
          </div>
        )}
        {selected.closedAt && (
          <div className={styles.historyTimelineItem} role="listitem">
            <strong>{selected.autoClosed ? 'Automatically Closed' : 'Closed'}</strong>
            <time dateTime={selected.closedAt}>{new Date(selected.closedAt).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time>
          </div>
        )}
        {!!selected.reopenCount && (
          <div className={styles.historyTimelineItem} role="listitem">
            <strong>Reopened</strong>
            <p>Reopened {selected.reopenCount} {selected.reopenCount === 1 ? 'time' : 'times'}.</p>
          </div>
        )}
      </div>
    )}
  </>;
  return <div>
    <div className={styles.requestTools}>
      <SearchBox placeholder="Search your requests" ariaLabel="Search your requests" value={query} onChange={(_, v) => setQuery(v || '')} />
      <Dropdown ariaLabel="Filter by status" selectedKey={status} options={[{ key: '', text: 'All statuses' }, ...Array.from(new Set(items.map(i => i.status))).map(s => ({ key: s, text: s }))]}
        onChange={(_, option) => setStatus(String(option?.key || ''))} />
      <DefaultButton text="Refresh" disabled={busy} onClick={() => { load().catch(() => undefined); }} />
      <DefaultButton text="Export CSV" iconProps={{ iconName: 'ExcelDocument' }}
        disabled={busy || filtered.length === 0}
        onClick={() => {
          const csv = exportTicketsToCsv(filtered);
          const dateStr = new Date().toISOString().slice(0, 10);
          downloadCsv(`my-service-desk-requests-${dateStr}.csv`, csv);
        }} />
    </div>
    {busy && !items.length ? <Spinner label="Loading your requests" /> : error ? <MessageBar messageBarType={MessageBarType.error}>{error} Use Refresh to retry.</MessageBar> :
      items.length === 0 ? (
        <div className={styles.emptyStateContainer} role="status">
          <div className={styles.emptyStateIconCircle}>
            <Icon iconName="Ticket" styles={{ root: { fontSize: 28, color: '#003893' } }} />
          </div>
          <h4>No requests submitted yet</h4>
          <p>Submit your first IT service or incident request using the Service Catalog above.</p>
        </div>
      ) : <>
        <p className={styles.welcome}>Showing your latest 100 submissions. Refresh to check routing progress.</p>
        {filtered.length === 0 ? (
          <div className={styles.emptyStateContainer} role="status">
            <div className={styles.emptyStateIconCircle}>
              <Icon iconName="SearchIssue" styles={{ root: { fontSize: 26, color: '#f05a00' } }} />
            </div>
            <h4>No matching requests found</h4>
            <p>We couldn&apos;t find any requests matching your filters. Try clearing your search query or selecting a different status.</p>
            {(query || status) && (
              <DefaultButton
                text="Clear filters"
                iconProps={{ iconName: 'ClearFilter' }}
                onClick={() => { setQuery(''); setStatus(''); }}
                styles={{ root: { marginTop: 8, borderRadius: 20 } }}
              />
            )}
          </div>
        ) : (
          <div className={styles.myRequestsSplit}>
            <div className={styles.myRequestsListPane} role="list" aria-label="Submitted requests">
              {filtered.map(item => {
                const isSelected = (selected?.id ?? filtered[0]?.id) === item.id;
                const borderStripe = item.priority === 'P1' ? '#dc2626' : item.priority === 'P2' ? '#f05a00' : item.priority === 'P3' ? '#003893' : '#94a3b8';
                return (
                  <button
                    key={item.id}
                    type="button"
                    role="listitem"
                    className={`${styles.myRequestCard} ${isSelected ? styles.myRequestCardActive : ''}`}
                    style={!isSelected ? { borderLeftColor: borderStripe } : undefined}
                    onClick={() => setSelectedId(item.id)}
                  >
                    <div className={styles.railTicketTop}>
                      <span className={styles.railTicketRef}>{item.ticketNumber}</span>
                      <span className={`${styles.statusBadge} ${getStatusClass(item.status)}`}>{item.status}</span>
                    </div>
                    <div className={styles.railTicketSubject}>{item.subject}</div>
                    <div className={styles.metaBadges} style={{ marginTop: 6 }}>
                      {item.priority && <span className={`${styles.priorityBadge} ${getPriorityClass(item.priority)}`}>{item.priority}</span>}
                      <time dateTime={item.created} className={styles.timestamp}>
                        {new Date(item.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}
                      </time>
                    </div>
                  </button>
                );
              })}
            </div>
            <div className={styles.myRequestsDetailPane} role="region" aria-label="Selected ticket details">
              {details || (() => {
                const fallback = filtered[0];
                if (!fallback) return null;
                return (
                  <div style={{ color: '#556376', fontSize: 13 }}>
                    Select a ticket from the list on the left to view full lifecycle status, specifications, and public updates.
                    <div style={{ marginTop: 12 }}>
                      <PrimaryButton text={`Open ${fallback.ticketNumber}`} onClick={() => setSelectedId(fallback.id)} />
                    </div>
                  </div>
                );
              })()}
            </div>
          </div>
        )}
      </>}
    {!busy && !error && requestId && !items.some(i => i.id === requestId) && <MessageBar>This request is not in your latest 100 submissions. Check the reference or contact the service desk.</MessageBar>}
    {cancelTarget && (
      <Dialog
        hidden={!cancelTarget}
        onDismiss={() => { if (!cancelling) setCancelTarget(undefined); }}
        dialogContentProps={{
          type: DialogType.normal,
          title: `Cancel request ${cancelTarget.ticketNumber}`,
          subText: 'Are you sure you want to cancel this request? A reason is required for the audit record.'
        }}
      >
        {cancelError && <MessageBar messageBarType={MessageBarType.error}>{cancelError}</MessageBar>}
        <TextField
          label="Cancellation reason"
          required
          multiline
          rows={3}
          maxLength={1000}
          placeholder="e.g. Issue resolved on its own, requested in error, or no longer required."
          value={cancelReason}
          onChange={(_, val) => setCancelReason(val || '')}
        />
        <DialogFooter>
          <PrimaryButton
            text={cancelling ? 'Cancelling…' : 'Confirm cancellation'}
            disabled={cancelling || cancelReason.trim().length < 5}
            onClick={() => { handleCancel().catch(() => undefined); }}
          />
          <DefaultButton text="Keep request" disabled={cancelling} onClick={() => setCancelTarget(undefined)} />
        </DialogFooter>
      </Dialog>
    )}
  </div>;
}
