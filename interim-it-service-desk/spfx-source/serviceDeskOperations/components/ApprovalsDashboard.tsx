import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  Icon,
  IDropdownOption,
  MessageBar,
  MessageBarType,
  SearchBox,
  Shimmer
} from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import {
  affectedAudienceLabel,
  PendingApprovalOverview,
  TicketService
} from '../../serviceDesk/domain/tickets';
import { exportApprovalsToCsv, downloadCsv } from '../../serviceDesk/domain/export';
import ChangeRequestSummary from '../../serviceDesk/components/ChangeRequestSummary';
import ChangeTriageDispatchPanel from './ChangeTriageDispatchPanel';
import styles from './ServiceDeskOperations.module.scss';
import deskStyles from '../../serviceDesk/components/ServiceDesk.module.scss';

export interface IApprovalsDashboardProps {
  service: TicketService;
  currentUserEmail?: string;
  currentUserName?: string;
}

type AgingFilter = 'all' | 'normal' | 'overdue' | 'critical';

function getStatusClass(status: string): string {
  switch (status) {
    case 'New': return deskStyles.status_New;
    case 'Assigned': return deskStyles.status_Assigned;
    case 'In Progress': return deskStyles.status_InProgress;
    case 'Pending Approval': return deskStyles.status_PendingApproval;
    case 'Resolved': return deskStyles.status_Resolved;
    case 'Closed': return deskStyles.status_Closed;
    default: return '';
  }
}

function getPriorityClass(priority?: string): string {
  switch (priority) {
    case 'P1': return deskStyles.priority_P1;
    case 'P2': return deskStyles.priority_P2;
    case 'P3': return deskStyles.priority_P3;
    case 'P4': return deskStyles.priority_P4;
    default: return '';
  }
}

function formatAge(ageHours: number): string {
  if (ageHours < 1) return 'Just now (<1h)';
  if (ageHours < 24) return `${Math.round(ageHours)}h ago`;
  const days = Math.floor(ageHours / 24);
  const remainingHours = Math.round(ageHours % 24);
  return `${days}d ${remainingHours}h ago`;
}

export default function ApprovalsDashboard({ service, currentUserEmail, currentUserName }: IApprovalsDashboardProps): React.ReactElement {
  const [items, setItems] = React.useState<PendingApprovalOverview[]>([]);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [categoryFilter, setCategoryFilter] = React.useState<string>('all');
  const [agingFilter, setAgingFilter] = React.useState<AgingFilter>('all');
  const [expandedIds, setExpandedIds] = React.useState<Set<number>>(new Set());
  const [nudgingId, setNudgingId] = React.useState<number>();
  const [nudgedIds, setNudgedIds] = React.useState<Set<number>>(new Set());
  const [nudgeMessage, setNudgeMessage] = React.useState<string>('');

  const load = React.useCallback(async (): Promise<void> => {
    setLoading(true);
    setError('');
    try {
      const data = await service.getAllPendingApprovals();
      setItems(data);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not load pending approvals.');
    } finally {
      setLoading(false);
    }
  }, [service]);

  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  React.useEffect(() => {
    if (items.length > 0) {
      const params = new URLSearchParams(window.location.search);
      const ticketParam = params.get('ticket');
      if (ticketParam && /^[1-9][0-9]{0,9}$/.test(ticketParam)) {
        const id = Number(ticketParam);
        if (id <= 2147483647) {
          setExpandedIds(prev => {
            const next = new Set<number>();
            prev.forEach(val => next.add(val));
            next.add(id);
            return next;
          });
        }
      }
    }
  }, [items]);

  const handleNudge = async (ticketId: number): Promise<void> => {
    setNudgingId(ticketId);
    setNudgeMessage('');
    try {
      const opId = Guid.newGuid().toString();
      await service.nudgeApprover(ticketId, opId);
      setNudgedIds(prev => new Set(prev).add(ticketId));
      setNudgeMessage(`Approval reminder queued on ticket #${ticketId}.`);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not queue reminder.');
    } finally {
      setNudgingId(undefined);
    }
  };

  const toggleExpand = (id: number): void => {
    setExpandedIds(prev => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  // Metrics
  const totalPending = items.length;
  const normalCount = items.filter(a => a.ageHours < 24).length;
  const overdueCount = items.filter(a => a.ageHours >= 24 && a.ageHours < 48).length;
  const criticalCount = items.filter(a => a.ageHours >= 48).length;

  // Categories
  const categoryOptions: IDropdownOption[] = React.useMemo(() => {
    const set = new Set(items.map(a => a.categoryCode).filter(Boolean));
    const opts: IDropdownOption[] = [{ key: 'all', text: 'All Categories' }];
    set.forEach(code => {
      opts.push({ key: code, text: code });
    });
    return opts;
  }, [items]);

  // Filtered Items
  const filtered = React.useMemo(() => {
    return items.filter(a => {
      if (categoryFilter !== 'all' && a.categoryCode !== categoryFilter) return false;
      if (agingFilter === 'normal' && a.ageHours >= 24) return false;
      if (agingFilter === 'overdue' && (a.ageHours < 24 || a.ageHours >= 48)) return false;
      if (agingFilter === 'critical' && a.ageHours < 48) return false;
      if (query.trim()) {
        const q = query.toLowerCase().trim();
        const numMatch = (a.ticketNumber || '').toLowerCase().includes(q);
        const subjMatch = (a.subject || '').toLowerCase().includes(q);
        const descMatch = (a.description || '').toLowerCase().includes(q);
        const reqNameMatch = (a.requesterName || '').toLowerCase().includes(q);
        const reqEmailMatch = (a.requesterEmail || '').toLowerCase().includes(q);
        const mgrMatch = (a.managerEmail || '').toLowerCase().includes(q);
        const sysMatch = (a.accessSystem || '').toLowerCase().includes(q);
        const softMatch = (a.softwareApplication || '').toLowerCase().includes(q);
        const devMatch = (a.deviceType || '').toLowerCase().includes(q);
        if (!numMatch && !subjMatch && !descMatch && !reqNameMatch && !reqEmailMatch && !mgrMatch && !sysMatch && !softMatch && !devMatch) {
          return false;
        }
      }
      return true;
    }).sort((a, b) => b.ageHours - a.ageHours); // Oldest / longest waiting first
  }, [items, categoryFilter, agingFilter, query]);

  const handleExportCsv = (): void => {
    const csv = exportApprovalsToCsv(filtered);
    const dateStr = new Date().toISOString().slice(0, 10);
    downloadCsv(`pending-approvals-governance-${dateStr}.csv`, csv);
  };

  return (
    <div className={styles.approvalsLayout}>
      <div className={styles.approvalsHeader}>
        <div>
          <h3>Pending Approvals Governance</h3>
          <p className={styles.approvalsSubtext}>
            Organization-wide oversight of requests currently awaiting Line Manager and Executive sign-off across ExampleOrg, ExampleOrg, and ExampleOrg.
          </p>
        </div>
        <div className={styles.approvalsHeaderActions}>
          <DefaultButton
            text="Export CSV"
            iconProps={{ iconName: 'Download' }}
            onClick={handleExportCsv}
            disabled={filtered.length === 0}
          />
          <DefaultButton
            text="Refresh"
            iconProps={{ iconName: 'Refresh' }}
            onClick={() => { load().catch(() => undefined); }}
            disabled={loading}
          />
        </div>
      </div>

      {/* KPI Cards */}
      <div className={styles.approvalsMetricsGrid}>
        <div className={styles.metricCard}>
          <div className={styles.metricHeader}>
            <span>Total Pending</span>
            <Icon iconName="CheckList" />
          </div>
          <div className={styles.metricValue}>{totalPending}</div>
          <div className={styles.metricSubtext}>Across all departments</div>
        </div>

        <div className={styles.metricCard}>
          <div className={styles.metricHeader}>
            <span>On Track (&lt;24h)</span>
            <Icon iconName="Clock" />
          </div>
          <div className={styles.metricValue}>{normalCount}</div>
          <div className={styles.metricSubtext}>Within initial SLA window</div>
        </div>

        <div className={`${styles.metricCard} ${overdueCount > 0 ? styles.metricWarning : ''}`}>
          <div className={styles.metricHeader}>
            <span>Overdue (&gt;24h)</span>
            <Icon iconName="Warning" />
          </div>
          <div className={styles.metricValue}>{overdueCount}</div>
          <div className={styles.metricSubtext}>Awaiting manager response</div>
        </div>

        <div className={`${styles.metricCard} ${criticalCount > 0 ? styles.metricCritical : ''}`}>
          <div className={styles.metricHeader}>
            <span>Critical (&gt;48h)</span>
            <Icon iconName="ErrorBadge" />
          </div>
          <div className={styles.metricValue}>{criticalCount}</div>
          <div className={styles.metricSubtext}>Requires immediate follow-up</div>
        </div>
      </div>

      {/* Toolbar */}
      <div className={styles.approvalsToolbar}>
        <div className={styles.searchBoxWrap}>
          <SearchBox
            placeholder="Search by ticket, subject, requester, or manager email..."
            value={query}
            onChange={(_, val) => setQuery(val || '')}
            onClear={() => setQuery('')}
          />
        </div>

        <div style={{ minWidth: 160 }}>
          <Dropdown
            selectedKey={categoryFilter}
            options={categoryOptions}
            onChange={(_, opt) => setCategoryFilter(opt ? String(opt.key) : 'all')}
          />
        </div>

        <div className={styles.agingFilterChips}>
          <button
            type="button"
            className={`${styles.agingChip} ${agingFilter === 'all' ? styles.agingChipActive : ''}`}
            onClick={() => setAgingFilter('all')}
          >
            All ({totalPending})
          </button>
          <button
            type="button"
            className={`${styles.agingChip} ${agingFilter === 'normal' ? styles.agingChipActive : ''}`}
            onClick={() => setAgingFilter('normal')}
          >
            &lt;24h ({normalCount})
          </button>
          <button
            type="button"
            className={`${styles.agingChip} ${agingFilter === 'overdue' ? styles.agingChipWarningActive : ''}`}
            onClick={() => setAgingFilter('overdue')}
          >
            &gt;24h Overdue ({overdueCount})
          </button>
          <button
            type="button"
            className={`${styles.agingChip} ${agingFilter === 'critical' ? styles.agingChipCriticalActive : ''}`}
            onClick={() => setAgingFilter('critical')}
          >
            &gt;48h Critical ({criticalCount})
          </button>
        </div>
      </div>

      {error && (
        <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>
          {error}
        </MessageBar>
      )}

      {nudgeMessage && (
        <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setNudgeMessage('')}>
          {nudgeMessage}
        </MessageBar>
      )}

      {loading ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
          <Shimmer height={70} />
          <Shimmer height={70} />
          <Shimmer height={70} />
        </div>
      ) : filtered.length === 0 ? (
        <div className={styles.emptyState}>
          <Icon iconName="CompletedSolid" style={{ fontSize: 32, color: '#107c10', marginBottom: 8 }} />
          <h5>{items.length === 0 ? 'All Approvals Clear' : 'No Matching Approvals'}</h5>
          <p>
            {items.length === 0
              ? 'There are currently no requests pending line manager or executive approval.'
              : 'Try clearing your search query or adjusting your category/aging filters.'}
          </p>
        </div>
      ) : (
        <div className={styles.approvalsList}>
          {filtered.map(item => {
            const isExpanded = expandedIds.has(item.id);
            const isOverdue = item.ageHours >= 24 && item.ageHours < 48;
            const isCritical = item.ageHours >= 48;

            return (
              <div
                key={item.id}
                className={`${styles.approvalCard} ${isCritical ? styles.approvalCardCritical : isOverdue ? styles.approvalCardOverdue : ''}`}
              >
                <div className={styles.approvalCardHeader}>
                  <div className={styles.approvalTitleBlock}>
                    <span className={styles.approvalTicketNumber}>{item.ticketNumber}</span>
                    <h4 className={styles.approvalSubject}>{item.subject}</h4>
                    <span className={`${deskStyles.categoryBadge}`}>{item.categoryCode}</span>
                    {item.approvalNeedsReview ? (
                      <span className={styles.stageBadgeProcurement}>Legacy procurement · Review needed</span>
                    ) : item.categoryCode === 'HARDWARE' && (
                      <span className={styles.stageBadgeManager}>
                        <Icon iconName="Contact" style={{ fontSize: 11 }} /> Line manager approval
                      </span>
                    )}
                    {item.priority && (
                      <span className={`${deskStyles.priorityBadge} ${getPriorityClass(item.priority)}`}>
                        {item.priority}
                      </span>
                    )}
                  </div>

                  <div className={styles.approvalStatusBlock}>
                    <span className={`${deskStyles.statusBadge} ${getStatusClass(item.status)}`}>
                      {item.status}
                    </span>
                    <span
                      className={`${styles.agingPill} ${
                        isCritical
                          ? styles.agingPillCritical
                          : isOverdue
                          ? styles.agingPillWarning
                          : styles.agingPillNormal
                      }`}
                    >
                      <Icon
                        iconName={isCritical ? 'ErrorBadge' : isOverdue ? 'Warning' : 'Clock'}
                        style={{ fontSize: 12 }}
                      />
                      {isCritical
                        ? `Critical (${formatAge(item.ageHours)})`
                        : isOverdue
                        ? `Overdue (${formatAge(item.ageHours)})`
                        : `<24h (${formatAge(item.ageHours)})`}
                    </span>
                  </div>
                </div>

                <div className={styles.approvalMetaGrid}>
                  <div className={styles.metaItem}>
                    <span className={styles.metaLabel}>Requester:</span>
                    <span className={styles.metaValue}>
                      {item.requesterName || item.requesterEmail || 'Unknown'}
                      {item.requesterEmail && item.requesterName ? ` (${item.requesterEmail})` : ''}
                    </span>
                  </div>

                  <div className={styles.metaItem}>
                    <span className={styles.metaLabel}>{item.approvalNeedsReview ? 'Recorded approver:' : 'Line Manager:'}</span>
                    <span className={styles.metaValueHighlight}>{item.managerEmail}</span>
                  </div>

                  <div className={styles.metaItem}>
                    <span className={styles.metaLabel}>Submitted:</span>
                    <span className={styles.metaValue}>
                      <time dateTime={item.created}>{new Date(item.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</time>
                    </span>
                  </div>

                  <div className={styles.metaActions}>
                    {!item.approvalNeedsReview && (
                      nudgedIds.has(item.id) ? (
                        <span className={styles.nudgeSuccessBadge}>
                          <Icon iconName="CheckMark" /> Reminder Queued
                        </span>
                      ) : (
                        <DefaultButton
                          text={nudgingId === item.id ? 'Sending…' : 'Remind Manager'}
                          iconProps={{ iconName: 'Mail' }}
                          onClick={() => handleNudge(item.id)}
                          disabled={nudgingId === item.id}
                          styles={{ root: { height: 28, fontSize: 12 } }}
                        />
                      )
                    )}
                    <DefaultButton
                      text={isExpanded ? 'Hide Details' : 'View Details'}
                      iconProps={{ iconName: isExpanded ? 'ChevronUp' : 'ChevronDown' }}
                      onClick={() => toggleExpand(item.id)}
                      styles={{ root: { height: 28, fontSize: 12 } }}
                    />
                  </div>
                </div>

                {isExpanded && (
                  <div className={styles.approvalDetailsDrawer}>
                    <div className={styles.detailGrid} style={{ marginBottom: 12 }}>
                      {item.requestType && <div><strong>Request Type:</strong> {item.requestType}</div>}
                      {item.changeRequestRef && <div><strong>RFC / Change Ref:</strong> {item.changeRequestRef}</div>}
                      {item.onBehalfOf && <div><strong>Raised On Behalf Of:</strong> {item.onBehalfOf}</div>}
                    </div>

                    {item.description && (
                      <div className={styles.detailSection}>
                        <span className={styles.detailLabel}>Description & Justification:</span>
                        <p className={styles.detailText}>{item.description}</p>
                      </div>
                    )}
                    <ChangeRequestSummary {...item} />
                    <ChangeTriageDispatchPanel
                      currentUserEmail={currentUserEmail}
                      currentUserName={currentUserName}
                      service={service}
                      ticket={item}
                      onUpdated={load}
                    />

                    {item.accessSystem && (
                      <div className={styles.detailGrid}>
                        <div><strong>Target System:</strong> {item.accessSystem}</div>
                        <div><strong>Access Level:</strong> {item.accessLevel || 'Standard'}</div>
                        <div><strong>Duration:</strong> {item.accessDuration || 'Permanent'}</div>
                        {item.accessEndDate && <div><strong>End Date:</strong> {item.accessEndDate}</div>}
                        {item.accessJustification && <div style={{ gridColumn: '1 / -1' }}><strong>Access Justification:</strong> {item.accessJustification}</div>}
                      </div>
                    )}

                    {item.softwareApplication && (
                      <div className={styles.detailGrid}>
                        <div><strong>Application:</strong> {item.softwareApplication}</div>
                        <div><strong>License Needed:</strong> {item.licenceNeeded || 'No'}</div>
                        {item.softwareVersion && <div><strong>Version:</strong> {item.softwareVersion}</div>}
                        {item.softwareError && <div style={{ gridColumn: '1 / -1' }}><strong>Error Details:</strong> {item.softwareError}</div>}
                      </div>
                    )}

                    {item.deviceType && (
                      <div className={styles.detailGrid}>
                        <div><strong>Device Type:</strong> {item.deviceType}</div>
                        {item.assetTag && <div><strong>Asset Tag:</strong> {item.assetTag}</div>}
                        {item.hardwareError && <div style={{ gridColumn: '1 / -1' }}><strong>Hardware Notes:</strong> {item.hardwareError}</div>}
                      </div>
                    )}

                    {item.hardwareProcurement && (
                      <div className={styles.procurementDossier}>
                        <div className={styles.dossierTitle}>
                          <Icon iconName="Certificate" /> IT Procurement Collation Dossier
                        </div>
                        <div className={styles.detailGrid}>
                          {item.hardwareProcurement.vendor && <div><strong>Vendor / Sourced From:</strong> {item.hardwareProcurement.vendor}</div>}
                          {item.hardwareProcurement.estimatedCost && <div><strong>Estimated Cost:</strong> {item.hardwareProcurement.estimatedCost}</div>}
                          {item.hardwareProcurement.availability && <div><strong>Availability / ETA:</strong> {item.hardwareProcurement.availability}</div>}
                          {item.hardwareProcurement.cioEmail && <div><strong>Executive Reviewer:</strong> {item.hardwareProcurement.cioEmail}</div>}
                        </div>
                        {item.hardwareProcurement.procurementNotes && (
                          <div style={{ fontSize: 12, color: 'var(--desk-secondary, #605e5c)' }}>
                            <strong>Procurement Notes:</strong> {item.hardwareProcurement.procurementNotes}
                          </div>
                        )}
                      </div>
                    )}

                    {item.affectedAudience && (
                      <div className={styles.detailFooterNote}>
                        Impacted Audience: <strong>{affectedAudienceLabel(item.affectedAudience) || item.affectedAudience}</strong> · Reported Impact: <strong>{item.reportedImpact}</strong> · Urgency: <strong>{item.urgency}</strong>
                      </div>
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
