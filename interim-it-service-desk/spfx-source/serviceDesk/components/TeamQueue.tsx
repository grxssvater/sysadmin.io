import useActionReceipt from './useActionReceipt';
import AssignmentPicker from './AssignmentPicker';
import TicketRow from './TicketRow';
import TicketAttachments from './TicketAttachments';
import ApplicationSupportSummary from './ApplicationSupportSummary';
import ChangeRequestSummary from './ChangeRequestSummary';
import HROnboardingSummary from './HROnboardingSummary';
import CloudProvisioningSummary from './CloudProvisioningSummary';
import {
  parseCloudProvisioningFromDescription,
  cloudProviders,
  cloudEnvironments,
  infrastructureDisciplines
} from '../domain/cloudProvisioning';
import ProductHandoff from '../../serviceDeskOperations/components/ProductHandoff';
import * as React from 'react';
import { DefaultButton, Dropdown, Icon, MessageBar, MessageBarType, PrimaryButton, SearchBox, Shimmer } from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import { affectedAudienceLabel, AgentTicket, AssignmentReceipt, TicketService, canReassignTicket, isUnassignedTicket } from '../domain/tickets';
import { exportTicketsToCsv, downloadCsv } from '../domain/export';
import styles from './ServiceDesk.module.scss';
import ImpactAssessment from './ImpactAssessment';
import Resolution from './Resolution';
import HardwareSummary from './HardwareSummary';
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

export default function TeamQueue({ service, ticketId, currentUserEmail }: { service: TicketService; ticketId?: number; currentUserEmail?: string }): React.ReactElement {
  const [isAdmin, setIsAdmin] = React.useState(false);
  React.useEffect(() => {
    service.isAdminUser?.().then(setIsAdmin).catch(() => setIsAdmin(false));
  }, [service]);
  const [items, setItems] = React.useState<AgentTicket[]>([]);
  const [busy, setBusy] = React.useState(true);
  const [saving, setSaving] = React.useState(false);
  const [error, setError] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [status, setStatus] = React.useState('');
  const [providerFilter, setProviderFilter] = React.useState<string>('all');
  const [envFilter, setEnvFilter] = React.useState<string>('all');
  const [disciplineFilter, setDisciplineFilter] = React.useState<string>('all');
  const [newestFirst, setNewestFirst] = React.useState(true);
  const [selectedId, setSelectedId] = React.useState<number | undefined>(ticketId);
  const [command, setCommand] = React.useState<{ ticket: AgentTicket; operationId: string; agentId?: number; receipt?: AssignmentReceipt }>();
  const operationId = command?.operationId;

  const commandTicketId = command?.ticket.id;
  const receiveAssignment = React.useCallback(async (result: AssignmentReceipt): Promise<void> => {
    if (commandTicketId === undefined) return;
    setCommand(current => current?.operationId === result.operationId ? { ...current, receipt: result } : current);
    if (result.state === 'Applied' || result.state === 'Stale') {
      try {
        const [ticket] = await service.getTeamRequests(commandTicketId, newestFirst);
        setItems(current => ticket ? current.map(item => item.id === commandTicketId ? ticket : item) : current.filter(item => item.id !== commandTicketId));
      } catch {
        setError('The action result is available. Refresh the queue to see the latest ticket.');
      }
    }
  }, [service, commandTicketId, newestFirst]);
  const automaticChecksFinished = useActionReceipt(service, command?.receipt, receiveAssignment);

  const load = React.useCallback(async (): Promise<void> => {
    setBusy(true); setError('');
    try {
      let latest = await service.getTeamRequests(undefined, newestFirst);
      if (ticketId && !latest.some(ticket => ticket.id === ticketId)) {
        latest = [...latest, ...await service.getTeamRequests(ticketId, newestFirst)];
      }
      setItems(latest);
      if (operationId) {
        const receipt = await service.getAssignment(operationId);
        if (receipt) setCommand(current => current?.operationId === operationId ? { ...current, receipt } : current);
      }
    } catch (e) { setError(e instanceof Error ? e.message : 'Could not load the queue.'); }
    finally { setBusy(false); }
  }, [service, operationId, ticketId, newestFirst]);
  React.useEffect(() => { load().catch(() => undefined); }, [load]);
  React.useEffect(() => { setSelectedId(ticketId); }, [ticketId]);
  const selected = items.find(i => i.id === selectedId);
  const unassigned = selected && isUnassignedTicket(selected);
  const canReassign = selected && canReassignTicket(selected);
  const isSelectedCommand = command?.ticket.id === selected?.id;
  const commandPending = isSelectedCommand && (!command?.receipt || command.receipt.state === 'Pending');
  const assign = async (agentId?: number): Promise<void> => {
    if (!selected || saving) return;
    if (isSelectedCommand && command?.receipt && command.receipt.state !== 'Pending') return;
    const next: { ticket: AgentTicket; operationId: string; agentId?: number; receipt?: AssignmentReceipt } =
      (command && isSelectedCommand && !command.receipt)
        ? command
        : { ticket: selected, operationId: Guid.newGuid().toString(), agentId };
    setCommand(next); setSaving(true); setError('');
    if (next.agentId === undefined) {
      setItems(curr => curr.map(it => it.id === selected.id ? {
        ...it,
        isAssignedToMe: true,
        assignedToName: 'You',
        status: it.status === 'New' ? 'In Progress' : it.status
      } : it));
    } else {
      setItems(curr => curr.map(it => it.id === selected.id ? {
        ...it,
        isAssignedToMe: false,
        assignedToId: next.agentId,
        assignedToName: 'Assigned Agent',
        status: it.status === 'New' ? 'In Progress' : it.status
      } : it));
    }
    try {
      const receipt = await (next.agentId === undefined
        ? service.assignToSelf(next.ticket, next.operationId)
        : service.assignToAgent(next.ticket, next.agentId, next.operationId));
      setCommand({ ...next, receipt });
    } catch (e) { setError(e instanceof Error ? e.message : 'Could not save this assignment. Retry the same action.'); }
    finally { setSaving(false); }
  };
  const handleOptimisticResolve = React.useCallback((resolvedTicketId: number, resolveCode: string, resolveNotes: string) => {
    setItems(curr => curr.map(item => item.id === resolvedTicketId ? {
      ...item,
      status: 'Resolved',
      resolutionCode: resolveCode,
      resolutionNotes: resolveNotes,
      resolvedAt: new Date().toISOString()
    } : item));
  }, []);

  const filtered = items.filter(i => {
    if (status && (status === 'unassigned' ? !!i.assignedToId : i.status !== status)) return false;
    if (query && !`${i.ticketNumber} ${i.subject}`.toLowerCase().includes(query.toLowerCase())) return false;
    if (providerFilter !== 'all' || envFilter !== 'all' || disciplineFilter !== 'all') {
      const cloud = parseCloudProvisioningFromDescription(i.description);
      if (!cloud) return false;
      if (providerFilter !== 'all' && cloud.cloudProvider !== providerFilter) return false;
      if (envFilter !== 'all' && cloud.cloudEnvironment !== envFilter) return false;
      if (disciplineFilter !== 'all' && (cloud.discipline || '') !== disciplineFilter) return false;
    }
    return true;
  }).sort((a, b) => (new Date(a.created).getTime() - new Date(b.created).getTime() || a.id - b.id) * (newestFirst ? -1 : 1));
  const finished = Boolean(command?.receipt && command.receipt.state !== 'Pending');
  const details = selected && <>
    <h4>{selected.ticketNumber}: {selected.subject}</h4>
    <p>{selected.status} · {selected.priority} · {selected.assignedToName || 'Unassigned'}</p>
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
    {(selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType) && (
      <ProductHandoff
        key={`product-${selected.id}`}
        service={service}
        ticket={selected}
        currentUserEmail={currentUserEmail}
        refreshQueue={load}
      />
    )}
    {selected.isOwnRequest ? <MessageBar>This is your request. Another agent must handle it.</MessageBar> :
      ((unassigned || canReassign) || (isSelectedCommand && !command?.receipt)) && <div className={styles.assignmentActions}>
        {isSelectedCommand && !command?.receipt ?
          <PrimaryButton text={saving ? 'Saving assignment…' : 'Retry assignment'} disabled={saving}
            onClick={() => { assign().catch(() => undefined); }} /> : <>
            {unassigned && <PrimaryButton text="Assign to me"
              styles={{ root: { backgroundColor: '#003893', borderColor: '#003893', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' }, rootHovered: { backgroundColor: '#002868', borderColor: '#002868', color: '#ffffff' }, rootPressed: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff' }, rootDisabled: { backgroundColor: '#f3f2f1', borderColor: '#c8c6c4', color: '#605e5c' } }}
              disabled={saving || commandPending} onClick={() => { assign().catch(() => undefined); }} />}
            {selected.canAssignToAgent && <AssignmentPicker key={selected.id} service={service} ticket={selected} disabled={saving || commandPending}
              onAssign={agentId => { assign(agentId).catch(() => undefined); }} />}
          </>}
      </div>}
    <TicketAttachments key={`attachments-${selected.id}`} service={service} ticketId={selected.id} allowUpload={!selected.isOwnRequest && ['New','Assigned','In Progress'].indexOf(selected.status) >= 0} />
    <Resolution key={`resolution-${selected.id}`} service={service} ticket={selected} refreshQueue={load} onOptimisticResolve={handleOptimisticResolve} assignmentPending={isSelectedCommand && commandPending} />
    <ImpactAssessment key={selected.id} service={service} ticket={selected} refreshQueue={load} />
    <MessageThread key={`public-${selected.id}`} service={service} ticketId={selected.id} allowPost={['New','Assigned','In Progress'].indexOf(selected.status) >= 0} />
    <MessageThread key={`internal-${selected.id}`} service={service} ticketId={selected.id} internal allowPost={!selected.isOwnRequest && ['New','Assigned','In Progress'].indexOf(selected.status) >= 0} />
  </>;
  return <div>
    {isAdmin && (
      <MessageBar messageBarType={MessageBarType.info} style={{ marginBottom: 12 }}>
        <strong>Administrator Multi-Queue Access:</strong> Unrestricted visibility into all support teams and tickets.
      </MessageBar>
    )}
    <div className={styles.operationsBridgeBanner}>
      <div className={styles.operationsBridgeContent}>
        <div className={styles.operationsBridgeIcon}>
          <Icon iconName="BIDashboard" styles={{ root: { fontSize: 24, color: '#003893' } }} />
        </div>
        <div className={styles.operationsBridgeText}>
          <strong>Looking for the full Operations Desk?</strong>
          <span>Access full-width triage, multi-select bulk assignments, real-time SLA countdowns, and the Cmd+K command palette on the dedicated Operations page.</span>
        </div>
      </div>
      <PrimaryButton
        text="Open Operations Desk ↗"
        href="/sites/ITServiceDesk/SitePages/Operations.aspx"
        target="_blank"
        styles={{
          root: {
            backgroundColor: '#003893',
            borderColor: '#003893',
            borderRadius: 20,
            fontWeight: 600,
            whiteSpace: 'nowrap'
          }
        }}
      />
    </div>
    <div className={`${styles.requestTools} ${styles.queueTools}`}>
      <SearchBox ariaLabel="Search team requests" placeholder="Search reference or subject" value={query} onChange={(_, value) => setQuery(value || '')} />
      <Dropdown ariaLabel="Filter team requests" selectedKey={status} options={[{ key: '', text: 'All statuses' }, { key: 'unassigned', text: 'Unassigned' }, { key: 'Assigned', text: 'Assigned' }, { key: 'In Progress', text: 'In progress' }, { key: 'Resolved', text: 'Resolved' }]}
        onChange={(_, option) => setStatus(String(option?.key || ''))} />
      <Dropdown ariaLabel="Filter by provider" placeholder="All Providers" selectedKey={providerFilter} options={[{ key: 'all', text: 'All Providers' }, ...cloudProviders.map(p => ({ key: p.key, text: p.text }))]}
        onChange={(_, option) => setProviderFilter(String(option?.key || 'all'))} />
      <Dropdown ariaLabel="Filter by environment" placeholder="All Environments" selectedKey={envFilter} options={[{ key: 'all', text: 'All Environments' }, ...cloudEnvironments.map(e => ({ key: e.key, text: e.text }))]}
        onChange={(_, option) => setEnvFilter(String(option?.key || 'all'))} />
      <Dropdown ariaLabel="Filter by discipline" placeholder="All Disciplines" selectedKey={disciplineFilter} options={[{ key: 'all', text: 'All Disciplines' }, ...infrastructureDisciplines.map(d => ({ key: d.key, text: d.text }))]}
        onChange={(_, option) => setDisciplineFilter(String(option?.key || 'all'))} />
      <DefaultButton toggle checked={newestFirst} text={newestFirst ? 'Newest first' : 'Oldest first'}
        ariaLabel={`Sort by creation date: ${newestFirst ? 'newest first. Switch to oldest first' : 'oldest first. Switch to newest first'}`}
        disabled={busy || saving} onClick={() => setNewestFirst(value => !value)} />
      <DefaultButton text="Refresh queue" disabled={busy || saving} onClick={() => { load().catch(() => undefined); }} />
      <DefaultButton text="Export CSV" iconProps={{ iconName: 'ExcelDocument' }}
        disabled={busy || saving || filtered.length === 0}
        onClick={() => {
          const csv = exportTicketsToCsv(filtered);
          const dateStr = new Date().toISOString().slice(0, 10);
          downloadCsv(`service-desk-team-queue-${dateStr}.csv`, csv);
        }} />
    </div>
    {ticketId && !busy && !error && !items.some(ticket => ticket.id === ticketId) && <MessageBar messageBarType={MessageBarType.warning}>This request is unavailable in your team queue. It may have closed or your access may have changed.</MessageBar>}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error} Refresh the queue or retry the saved action.</MessageBar>}
    {command?.receipt && <MessageBar messageBarType={command.receipt.state === 'Applied' ? MessageBarType.success : command.receipt.state === 'Pending' ? MessageBarType.info : MessageBarType.warning}>
      {command.receipt.message}{command.receipt.state === 'Pending' ? (automaticChecksFinished ? ' Use Refresh queue to check again.' : ' Checking for the result…') : ''}
    </MessageBar>}
    {command && finished && <DefaultButton text="Dismiss result" onClick={() => setCommand(undefined)} />}
    {busy && !items.length ? <div aria-label="Loading team queue" aria-busy="true"><Shimmer /><Shimmer /><Shimmer /></div> : (!error || items.length > 0) && <>
      <p className={styles.welcome}>{newestFirst ? 'Newest first' : 'Oldest first'} · up to 100 team requests. Your personal requests stay under My requests.</p>
      {!filtered.length ? (
        <div className={styles.emptyStateContainer} role="status">
          <div className={styles.emptyStateIconCircle}>
            <Icon
              iconName={items.length ? 'SearchIssue' : 'CompletedSolid'}
              styles={{ root: { fontSize: 26, color: items.length ? '#f05a00' : '#107c10' } }}
            />
          </div>
          <h4>{items.length ? 'No matching queue tickets' : 'Queue is completely clear!'}</h4>
          <p>
            {items.length
              ? `No requests match "${query || status}". Try clearing your filters or changing queue view.`
              : 'All tickets for your support team have been triaged and resolved.'}
          </p>
          {(query || status) && (
            <DefaultButton
              text="Clear queue filters"
              iconProps={{ iconName: 'ClearFilter' }}
              onClick={() => { setQuery(''); setStatus(''); }}
              styles={{ root: { marginTop: 8, borderRadius: 20 } }}
            />
          )}
        </div>
      ) : <ul className={styles.requestList}>
        {filtered.map(item => <TicketRow key={item.id} title={`${item.ticketNumber} · ${item.subject}`}
          expanded={item.id === selectedId} closeDisabled={saving}
          onToggle={() => setSelectedId(current => current === item.id ? undefined : item.id)}
          summary={<div className={styles.metaBadges}>
            <span className={`${styles.statusBadge} ${getStatusClass(item.status)}`}>{item.status}</span>
            <span className={`${styles.priorityBadge} ${getPriorityClass(item.priority)}`}>{item.priority}</span>
            <span className={styles.agentBadge}>{item.assignedToName || 'Unassigned'}</span>
            {(() => {
              const cloud = parseCloudProvisioningFromDescription(item.description);
              if (!cloud || (!cloud.cloudProvider && !cloud.cloudEnvironment && !cloud.discipline)) return null;
              const discOpt = infrastructureDisciplines.find(d => d.key === cloud.discipline);
              return (
                <>
                  {discOpt && (
                    <span style={{ fontSize: 10, padding: '1px 6px', borderRadius: 4, fontWeight: 600, backgroundColor: discOpt.badgeBg, color: discOpt.badgeColor, border: `1px solid ${discOpt.badgeColor}40` }}>
                      {discOpt.text}
                    </span>
                  )}
                  {cloud.cloudProvider && (
                    <span style={{ fontSize: 10, padding: '1px 6px', borderRadius: 4, fontWeight: 600, backgroundColor: '#f3f4f6', color: '#1f2937', border: '1px solid #e5e7eb' }}>
                      {cloud.cloudProvider}
                    </span>
                  )}
                  {cloud.cloudEnvironment && (
                    <span style={{ fontSize: 10, padding: '1px 6px', borderRadius: 4, fontWeight: 600, backgroundColor: cloud.cloudEnvironment === 'Production' ? '#fee2e2' : '#e0f2fe', color: cloud.cloudEnvironment === 'Production' ? '#b91c1c' : '#0369a1', border: '1px solid currentColor' }}>
                      {cloud.cloudEnvironment}
                    </span>
                  )}
                </>
              );
            })()}
            <time dateTime={item.created} className={styles.timestamp}>{new Date(item.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time>
          </div>}>
          {item.id === selectedId && details}
        </TicketRow>)}
      </ul>}
    </>}
  </div>;
}
