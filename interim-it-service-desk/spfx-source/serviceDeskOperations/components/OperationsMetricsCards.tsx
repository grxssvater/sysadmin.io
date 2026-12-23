import * as React from 'react';
import { Icon, Spinner, SpinnerSize } from '@fluentui/react';
import { OperationsMetrics } from '../../serviceDesk/domain/tickets';
import styles from './ServiceDeskOperations.module.scss';

export type MetricFilterType = 'backlog' | 'unassigned' | 'highPriority' | 'resolved' | 'slaRisk' | 'none';

export interface OperationsMetricsCardsProps {
  metrics?: OperationsMetrics;
  loading?: boolean;
  activeFilter?: MetricFilterType;
  onSelectFilter?: (filter: MetricFilterType) => void;
}

function getFilterLabel(filter: MetricFilterType): string {
  switch (filter) {
    case 'backlog': return 'All Open Backlog Requests';
    case 'unassigned': return 'Unassigned Queue (Pending Agent)';
    case 'highPriority': return 'P1 Critical & P2 High Incidents';
    case 'resolved': return 'Resolved & Closed Tickets';
    case 'slaRisk': return 'SLA Escalation Risk';
    default: return '';
  }
}

export default function OperationsMetricsCards({
  metrics,
  loading,
  activeFilter = 'none',
  onSelectFilter
}: OperationsMetricsCardsProps): React.ReactElement {
  if (loading && !metrics) {
    return (
      <div style={{ padding: '20px 0', textAlign: 'center' }}>
        <Spinner size={SpinnerSize.medium} label="Updating operational telemetry and queue metrics…" />
      </div>
    );
  }

  const m = metrics || {
    totalTickets: 0,
    openCount: 0,
    newCount: 0,
    assignedCount: 0,
    inProgressCount: 0,
    pendingApprovalCount: 0,
    resolvedCount: 0,
    closedCount: 0,
    p1CriticalCount: 0,
    p2HighCount: 0,
    p3StandardCount: 0,
    unassignedCount: 0,
    itSupportCount: 0,
    appSupportCount: 0,
    slaBreachRiskCount: 0
  };

  const highPriorityTotal = m.p1CriticalCount + m.p2HighCount;
  const resolvedTotal = m.resolvedCount + m.closedCount;

  const handleCardClick = (type: MetricFilterType): void => {
    if (onSelectFilter) {
      onSelectFilter(activeFilter === type ? 'none' : type);
    }
  };

  const handleKeyDown = (e: React.KeyboardEvent, type: MetricFilterType): void => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      handleCardClick(type);
    }
  };

  return (
    <div className={styles.metricsWrapper}>
      {activeFilter && activeFilter !== 'none' && (
        <div className={styles.activeFilterBar} role="status" aria-live="polite">
          <div className={styles.activeFilterContent}>
            <Icon iconName="Filter" className={styles.activeFilterIcon} />
            <span>
              Queue filtered by metric: <strong>{getFilterLabel(activeFilter)}</strong>
            </span>
          </div>
          <button
            type="button"
            className={styles.clearFilterBtn}
            onClick={() => onSelectFilter?.('none')}
            aria-label="Clear metric filter"
          >
            <Icon iconName="Clear" /> Reset filter
          </button>
        </div>
      )}

      <div className={styles.metricsGrid} role="region" aria-label="Operational Metrics Overview">
        {/* 1. Open Backlog */}
        <div
          role="button"
          tabIndex={0}
          aria-pressed={activeFilter === 'backlog'}
          aria-label={`Open Backlog: ${m.openCount} tickets. Click to drill down.`}
          className={`${styles.metricCard} ${styles.metricCardInteractive} ${activeFilter === 'backlog' ? styles.metricCardActive : ''}`}
          onClick={() => handleCardClick('backlog')}
          onKeyDown={e => handleKeyDown(e, 'backlog')}
        >
          <div className={styles.metricHeader}>
            <span>Open Backlog</span>
            <Icon iconName="WorkItem" />
          </div>
          <div className={styles.metricValue}>{m.openCount}</div>
          <p className={styles.metricSubtext}>
            {m.newCount} New · {m.assignedCount} Assigned · {m.inProgressCount} In Progress
          </p>
          <div className={styles.metricFooterRow}>
            <span className={`${styles.badgePill} ${m.openCount > 0 ? styles.badgeInfo : styles.badgeSuccess}`}>
              {m.pendingApprovalCount > 0 ? `${m.pendingApprovalCount} Pending Approval` : 'Normal Flow'}
            </span>
            <span className={styles.metricActionHint}>
              {activeFilter === 'backlog' ? 'Active filter ✓' : 'Drill down →'}
            </span>
          </div>
        </div>

        {/* 2. Unassigned Queue */}
        <div
          role="button"
          tabIndex={0}
          aria-pressed={activeFilter === 'unassigned'}
          aria-label={`Unassigned Queue: ${m.unassignedCount} tickets. Click to drill down.`}
          className={`${styles.metricCard} ${styles.metricCardInteractive} ${activeFilter === 'unassigned' ? styles.metricCardActive : ''}`}
          onClick={() => handleCardClick('unassigned')}
          onKeyDown={e => handleKeyDown(e, 'unassigned')}
        >
          <div className={styles.metricHeader}>
            <span>Unassigned Queue</span>
            <Icon iconName="Contact" />
          </div>
          <div className={styles.metricValue}>{m.unassignedCount}</div>
          <p className={styles.metricSubtext}>
            Tickets waiting for agent assignment
          </p>
          <div className={styles.metricFooterRow}>
            <span className={`${styles.badgePill} ${m.unassignedCount > 0 ? styles.badgeWarning : styles.badgeSuccess}`}>
              {m.unassignedCount > 0 ? 'Requires Lead Assignment' : 'All Requests Assigned'}
            </span>
            <span className={styles.metricActionHint}>
              {activeFilter === 'unassigned' ? 'Active filter ✓' : 'Drill down →'}
            </span>
          </div>
        </div>

        {/* 3. P1/P2 Exposure */}
        <div
          role="button"
          tabIndex={0}
          aria-pressed={activeFilter === 'highPriority'}
          aria-label={`P1 / P2 Priority: ${highPriorityTotal} tickets. Click to drill down.`}
          className={`${styles.metricCard} ${styles.metricCardInteractive} ${activeFilter === 'highPriority' ? styles.metricCardActive : ''}`}
          onClick={() => handleCardClick('highPriority')}
          onKeyDown={e => handleKeyDown(e, 'highPriority')}
        >
          <div className={styles.metricHeader}>
            <span>P1 / P2 Priority</span>
            <Icon iconName="IncidentTriangle" />
          </div>
          <div className={styles.metricValue}>{highPriorityTotal}</div>
          <p className={styles.metricSubtext}>
            {m.p1CriticalCount} P1 Critical · {m.p2HighCount} P2 High
          </p>
          <div className={styles.metricFooterRow}>
            <span className={`${styles.badgePill} ${m.p1CriticalCount > 0 ? styles.badgeCritical : highPriorityTotal > 0 ? styles.badgeWarning : styles.badgeSuccess}`}>
              {m.p1CriticalCount > 0 ? 'Critical Outage Active' : highPriorityTotal > 0 ? 'Elevated Attention' : 'Zero High Outages'}
            </span>
            <span className={styles.metricActionHint}>
              {activeFilter === 'highPriority' ? 'Active filter ✓' : 'Drill down →'}
            </span>
          </div>
        </div>

        {/* 4. Resolved & Closed Throughput */}
        <div
          role="button"
          tabIndex={0}
          aria-pressed={activeFilter === 'resolved'}
          aria-label={`Resolved & Closed: ${resolvedTotal} tickets. Click to drill down.`}
          className={`${styles.metricCard} ${styles.metricCardInteractive} ${activeFilter === 'resolved' ? styles.metricCardActive : ''}`}
          onClick={() => handleCardClick('resolved')}
          onKeyDown={e => handleKeyDown(e, 'resolved')}
        >
          <div className={styles.metricHeader}>
            <span>Resolved / Closed</span>
            <Icon iconName="CheckMark" />
          </div>
          <div className={styles.metricValue}>{resolvedTotal}</div>
          <p className={styles.metricSubtext}>
            {m.resolvedCount} Resolved · {m.closedCount} Closed
          </p>
          <div className={styles.metricFooterRow}>
            <span className={`${styles.badgePill} ${styles.badgeSuccess}`}>
              {m.totalTickets > 0 ? `${Math.round((resolvedTotal / m.totalTickets) * 100)}% Overall Fulfillment` : 'No Ticket History'}
            </span>
            <span className={styles.metricActionHint}>
              {activeFilter === 'resolved' ? 'Active filter ✓' : 'Drill down →'}
            </span>
          </div>
        </div>

        {/* 5. SLA Target Compliance */}
        <div
          role="button"
          tabIndex={0}
          aria-pressed={activeFilter === 'slaRisk'}
          aria-label={`SLA Health: ${m.slaBreachRiskCount} at risk. Click to drill down.`}
          className={`${styles.metricCard} ${styles.metricCardInteractive} ${activeFilter === 'slaRisk' ? styles.metricCardActive : ''}`}
          onClick={() => handleCardClick('slaRisk')}
          onKeyDown={e => handleKeyDown(e, 'slaRisk')}
        >
          <div className={styles.metricHeader}>
            <span>SLA Health</span>
            <Icon iconName="Clock" />
          </div>
          <div className={styles.metricValue}>{m.slaBreachRiskCount}</div>
          <p className={styles.metricSubtext}>
            Open tickets exceeding time thresholds
          </p>
          <div className={styles.metricFooterRow}>
            <span className={`${styles.badgePill} ${m.slaBreachRiskCount > 0 ? styles.badgeCritical : styles.badgeSuccess}`}>
              {m.slaBreachRiskCount > 0 ? 'SLA Attention Required' : '100% Target Window Adherence'}
            </span>
            <span className={styles.metricActionHint}>
              {activeFilter === 'slaRisk' ? 'Active filter ✓' : 'Drill down →'}
            </span>
          </div>
        </div>

        {/* 6. Team Queue Distribution */}
        <div className={styles.metricCard}>
          <div className={styles.metricHeader}>
            <span>Team Distribution</span>
            <Icon iconName="Group" />
          </div>
          <div className={styles.metricValue}>{m.itSupportCount} / {m.appSupportCount}</div>
          <p className={styles.metricSubtext}>
            {m.teamBreakdown && Object.keys(m.teamBreakdown).length > 2
              ? `${Object.keys(m.teamBreakdown).length} Queues Active`
              : 'IT Support vs Product/Application Support'}
          </p>
          <div className={styles.metricFooterRow}>
            <span className={`${styles.badgePill} ${styles.badgeInfo}`}>
              {m.totalTickets} Total Managed Tickets
            </span>
          </div>
        </div>
      </div>
    </div>
  );
}
