import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner } from '@fluentui/react';
import { AdminDiagnosticData, ControlledAuditSummary, TicketService } from '../domain/tickets';
import { exportTicketsToCsv, exportAuditTrailToCsv, downloadCsv } from '../domain/export';
import { downloadBinaryZip } from '../domain/auditExport';
import styles from './ServiceDesk.module.scss';

export interface AdminDashboardProps {
  service: TicketService;
  currentUserEmail?: string;
}

export default function AdminDashboard({ service, currentUserEmail }: AdminDashboardProps): React.ReactElement {
  const [isAdmin, setIsAdmin] = React.useState(false);
  React.useEffect(() => {
    service.isAdminUser?.().then(setIsAdmin).catch(() => setIsAdmin(false));
  }, [service]);
  const [data, setData] = React.useState<AdminDiagnosticData>();
  const [busy, setBusy] = React.useState(true);
  const [error, setError] = React.useState('');
  const [exporting, setExporting] = React.useState(false);
  const [exportingAudit, setExportingAudit] = React.useState(false);
  const [exportingControlledZip, setExportingControlledZip] = React.useState(false);
  const [lastAuditSummary, setLastAuditSummary] = React.useState<ControlledAuditSummary | undefined>(undefined);
  const [searchQuery, setSearchQuery] = React.useState('');
  const [selectedStatus, setSelectedStatus] = React.useState<'All' | 'Applied' | 'Rejected' | 'Stale' | 'Pending'>('All');
  const [expandedActionId, setExpandedActionId] = React.useState<number | null>(null);

  const load = React.useCallback(async (): Promise<void> => {
    setBusy(true);
    setError('');
    try {
      const diag = await service.getAdminDiagnostics();
      setData(diag);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not load administrative diagnostics.');
    } finally {
      setBusy(false);
    }
  }, [service]);

  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  const handleExportAll = async (): Promise<void> => {
    setExporting(true);
    try {
      const allTickets = await service.getTeamRequests(undefined, true);
      const csv = exportTicketsToCsv(allTickets);
      const dateStr = new Date().toISOString().slice(0, 10);
      downloadCsv(`exampleorg-servicedesk-audit-export-${dateStr}.csv`, csv);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Export failed.');
    } finally {
      setExporting(false);
    }
  };

  const handleExportControlledZip = async (): Promise<void> => {
    if (!service.exportControlledAuditArchive) {
      setError('Controlled audit archive export is unavailable in this environment.');
      return;
    }
    setExportingControlledZip(true);
    setError('');
    setLastAuditSummary(undefined);
    try {
      const archive = await service.exportControlledAuditArchive();
      downloadBinaryZip(archive.filename, archive.bytes);
      setLastAuditSummary(archive.summary);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Controlled audit archive export failed.');
    } finally {
      setExportingControlledZip(false);
    }
  };

  const filteredActions = React.useMemo(() => {
    if (!data?.recentActions) return [];
    return data.recentActions.filter(action => {
      if (selectedStatus !== 'All' && action.resultState !== selectedStatus) {
        return false;
      }
      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase().trim();
        const matchId = String(action.id).includes(q);
        const matchTicket = action.ticketId ? String(action.ticketId).includes(q) : false;
        const matchType = action.actionType.toLowerCase().includes(q);
        const matchOp = action.operationId.toLowerCase().includes(q);
        const matchActor = (action.actorName || '').toLowerCase().includes(q) || (action.actorEmail || '').toLowerCase().includes(q);
        const matchMsg = (action.resultMessage || '').toLowerCase().includes(q);
        return matchId || matchTicket || matchType || matchOp || matchActor || matchMsg;
      }
      return true;
    });
  }, [data?.recentActions, selectedStatus, searchQuery]);

  const handleExportAudit = (): void => {
    if (!data?.recentActions || data.recentActions.length === 0) return;
    setExportingAudit(true);
    try {
      const csv = exportAuditTrailToCsv(filteredActions);
      const dateStr = new Date().toISOString().slice(0, 10);
      downloadCsv(`exampleorg-servicedesk-action-audit-${dateStr}.csv`, csv);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Audit log export failed.');
    } finally {
      setExportingAudit(false);
    }
  };

  const auditMetrics = React.useMemo(() => {
    const list = data?.recentActions || [];
    const total = list.length;
    const applied = list.filter(a => a.resultState === 'Applied').length;
    const rejected = list.filter(a => a.resultState === 'Rejected').length;
    const stale = list.filter(a => a.resultState === 'Stale').length;
    const pending = list.filter(a => a.resultState === 'Pending').length;
    const appliedRate = total > 0 ? Math.round((applied / total) * 100) : 0;
    const uniqueActors = new Set(list.map(a => a.actorEmail || a.actorName).filter(Boolean)).size;
    return { total, applied, rejected, stale, pending, appliedRate, uniqueActors };
  }, [data?.recentActions]);

  if (busy && !data) {
    return <Spinner label="Loading service desk administration and health diagnostics…" />;
  }

  return (
    <div className={styles.adminDashboard}>
      <div className={styles.adminHeader}>
        <div>
          <h4>System Health & Diagnostics</h4>
          <p className={styles.welcome}>
            Configuration register, automation engine cursor, security groups and operational SLA targets.
          </p>
        </div>
        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          <PrimaryButton
            text={exportingControlledZip ? 'Building Audit ZIP...' : 'Controlled Audit Export (ZIP)'}
            iconProps={{ iconName: 'ZipFolder' }}
            disabled={!isAdmin || busy || exportingControlledZip}
            onClick={() => { handleExportControlledZip().catch(() => undefined); }}
          />
          <DefaultButton
            text={exporting ? 'Exporting...' : 'Export Ticket Register (CSV)'}
            iconProps={{ iconName: 'ExcelDocument' }}
            disabled={busy || exporting}
            onClick={() => { handleExportAll().catch(() => undefined); }}
          />
          <DefaultButton
            text="Refresh Diagnostics"
            iconProps={{ iconName: 'Refresh' }}
            disabled={busy}
            onClick={() => { load().catch(() => undefined); }}
          />
        </div>
      </div>

      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      {/* Engine Status Banner */}
      {data?.processingState && (
        <MessageBar
          messageBarType={data.processingState.enabled ? MessageBarType.success : MessageBarType.warning}
        >
          <strong>Intake Engine Status:</strong> {data.processingState.enabled ? 'Active & Processing' : 'Disabled'} ·{' '}
          <strong>Last Submission ID:</strong> #{data.processingState.lastSubmissionId} ·{' '}
          <strong>Last Action ID:</strong> #{data.processingState.lastActionId} ·{' '}
          <strong>Mailbox:</strong> {data.processingState.sharedMailbox}
        </MessageBar>
      )}

      {isAdmin && (
        <MessageBar messageBarType={MessageBarType.info} style={{ marginTop: 8, marginBottom: 8 }}>
          <strong>Administrator Console:</strong> Full administrative access active for {currentUserEmail}. All tenant telemetry, configuration, and audit logs are accessible.
        </MessageBar>
      )}

      {lastAuditSummary && (
        <MessageBar
          messageBarType={MessageBarType.success}
          onDismiss={() => setLastAuditSummary(undefined)}
          style={{ marginTop: 8, marginBottom: 8 }}
        >
          <strong>Controlled Audit Bundle Exported ({lastAuditSummary.generatedAtUtc}):</strong>{' '}
          {lastAuditSummary.requestCount} requests, {lastAuditSummary.approvalCount} approvals, {lastAuditSummary.actionCount} actions,{' '}
          {lastAuditSummary.publicUpdateCount} public updates, {lastAuditSummary.internalNoteCount} internal notes,{' '}
          {lastAuditSummary.attachmentCount} attachment manifest rows ({Math.max(1, Math.round(lastAuditSummary.archiveBytes / 1024))} KB ZIP).
        </MessageBar>
      )}

      {/* Metric Cards Grid */}
      <div className={styles.diagnosticCards}>
        <div className={styles.diagnosticCard}>
          <h5>Automation Pipeline</h5>
          <p><strong>Intake Engine Worker:</strong> ID <code>d2fc2b56-c742-57d1-ae4a-a0cfa0c3e1de</code></p>
          <p><strong>Cadence:</strong> 3-minute poll cursor with deduplicated operation IDs</p>
          <p><strong>Exact Actions Worker:</strong> ID <code>5da65534-f7a2-5a21-a905-0d28471d522b</code></p>
          <p><strong>Exact Intake Worker:</strong> ID <code>1657de7a-43ec-5cd6-85a9-8d6e30b35d24</code></p>
          <p><strong>Execution Status:</strong> Active / Started (Concurrency 3)</p>
        </div>

        <div className={styles.diagnosticCard}>
          <h5>Attachment Security Policy</h5>
          <p><strong>Staging Library:</strong> <code>SD Upload Staging</code></p>
          <p><strong>Status:</strong> {data?.attachmentPolicy ? (data.attachmentPolicy.enabled ? 'Active' : 'Disabled') : 'Active (Configured)'}</p>
          <p><strong>Per-Ticket Boundary:</strong> Up to 5 files · 10 MB per file</p>
          <p><strong>Allowed Extensions:</strong> {data?.attachmentPolicy?.extensions.join(', ') || 'pdf, png, jpg, jpeg, txt, docx, xlsx, csv'}</p>
          <p><strong>Access Model:</strong> Private uploader folders (Add/Read, no Delete)</p>
        </div>

        <div className={styles.diagnosticCard}>
          <h5>Operating Hours & SLAs</h5>
          <p><strong>Operating Window:</strong> Africa/Lagos (UTC+1) 08:00 to 17:00 WAT (Mon to Fri)</p>
          <p><strong>App Support Assignment:</strong> 10m Initial Queue Pickup</p>
          <p><strong>P1 Critical:</strong> 10m Response · 2h Workaround · 4h Resolution</p>
          <p><strong>P2 High:</strong> 30m Response · 4h Workaround · 8h Resolution</p>
          <p><strong>P3 Standard:</strong> 2h Response · 24h Business Resolution</p>
          <p><strong>Auto-closure QA:</strong> 5 business days after resolution without reopen</p>
        </div>

        <div className={styles.diagnosticCard}>
          <h5>Team Architecture & Leads</h5>
          <p><strong>IT Support:</strong> <code>operator@example.com</code></p>
          <p><strong>IT Leads & Executive:</strong> operator@example.com, operator@example.com (Admin/Deputy), operator@example.com (CIO)</p>
          <p><strong>App Support:</strong> <code>operator@example.com</code></p>
          <p><strong>App Lead:</strong> operator@example.com</p>
          <p><strong>Security Model:</strong> Mail-Enabled Security Groups for queue ACLs & alerts</p>
        </div>
      </div>

      {/* Category Routing Policies */}
      <section className={styles.adminSection}>
        <h5>Active Category Routing Policies ({data?.categories.length || 0})</h5>
        <div className={styles.adminTableContainer}>
          <table className={styles.adminTable}>
            <thead>
              <tr>
                <th>Code</th>
                <th>Category Title</th>
                <th>Target Owning Team</th>
                <th>Approval Requirement</th>
                <th>Priority Intake Floor</th>
              </tr>
            </thead>
            <tbody>
              {data?.categories.map(c => (
                <tr key={c.code}>
                  <td><strong>{c.code}</strong></td>
                  <td>{c.title}</td>
                  <td>{c.owningTeamTitle || (c.owningTeamId === 21 ? 'SD Application Support' : (c.owningTeamId === 13 ? 'IT Support Desk' : `Team ${c.owningTeamId}`))}</td>
                  <td>{c.requiresApproval ? 'Line Manager Approval (prevents self-approval)' : 'Direct to New (Zero Approval)'}</td>
                  <td>P3 Intake Floor (P2/P1 Outage Preserved)</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>

      {/* Governance Audit Trail & Action Queue */}
      <section className={styles.adminSection}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
          <div>
            <h5>Governance Audit Trail & Action Queue</h5>
            <p className={styles.welcome}>
              Immutable command queue, execution states, actor attribution, and cryptographic operation IDs. Failed or rejected actions retain audit evidence without direct list mutation.
            </p>
          </div>
          <PrimaryButton
            text={exportingAudit ? 'Exporting…' : 'Export Audit Log (CSV)'}
            iconProps={{ iconName: 'ExcelDocument' }}
            disabled={busy || exportingAudit || !filteredActions.length}
            onClick={handleExportAudit}
          />
        </div>

        {/* Telemetry Metrics */}
        <div className={styles.auditMetricsGrid}>
          <div className={styles.auditMetricCard}>
            <span>Audited Commands</span>
            <strong>{auditMetrics.total}</strong>
          </div>
          <div className={styles.auditMetricCard}>
            <span>Execution Success Rate</span>
            <strong>{auditMetrics.appliedRate}% ({auditMetrics.applied})</strong>
          </div>
          <div className={styles.auditMetricCard}>
            <span>Rejected / Stale Retries</span>
            <strong>{auditMetrics.rejected + auditMetrics.stale}</strong>
          </div>
          <div className={styles.auditMetricCard}>
            <span>Active Operators</span>
            <strong>{auditMetrics.uniqueActors}</strong>
          </div>
        </div>

        {/* Toolbar & Filters */}
        <div className={styles.auditToolbar}>
          <div className={styles.auditFilters}>
            {(['All', 'Applied', 'Rejected', 'Stale', 'Pending'] as const).map(status => {
              const count = status === 'All'
                ? (data?.recentActions.length || 0)
                : (data?.recentActions.filter(a => a.resultState === status).length || 0);
              const isActive = selectedStatus === status;
              return (
                <button
                  type="button"
                  key={status}
                  className={`${styles.auditFilterChip} ${isActive ? styles.auditFilterChipActive : ''}`}
                  onClick={() => setSelectedStatus(status)}
                >
                  {status} ({count})
                </button>
              );
            })}
          </div>
          <div style={{ minWidth: '260px', flex: '1 1 260px', maxWidth: '400px' }}>
            <SearchBox
              placeholder="Search by ID, action, ticket, actor, or operation…"
              ariaLabel="Search audit actions"
              value={searchQuery}
              onChange={(_, v) => setSearchQuery(v || '')}
              onClear={() => setSearchQuery('')}
            />
          </div>
        </div>

        {/* Audit Table */}
        {(!data?.recentActions || data.recentActions.length === 0) ? (
          <p>No audited actions recorded in the engine register.</p>
        ) : filteredActions.length === 0 ? (
          <div style={{ padding: '24px', textAlign: 'center', color: '#666666' }}>
            No audited actions match the current search or filter criteria.
          </div>
        ) : (
          <div className={styles.adminTableContainer}>
            <table className={styles.adminTable}>
              <thead>
                <tr>
                  <th>Command ID</th>
                  <th>Action Type</th>
                  <th>Ticket</th>
                  <th>Actor</th>
                  <th>State</th>
                  <th>Result / Execution Details</th>
                  <th>Created (WAT)</th>
                  <th>Inspect</th>
                </tr>
              </thead>
              <tbody>
                {filteredActions.map(action => {
                  const isExpanded = expandedActionId === action.id;
                  const stateClass = action.resultState === 'Applied'
                    ? styles.badgeSuccess
                    : action.resultState === 'Rejected'
                    ? styles.badgeError
                    : action.resultState === 'Stale'
                    ? styles.badgeWarning
                    : styles.badgePending;

                  return (
                    <React.Fragment key={action.id}>
                      <tr>
                        <td>
                          <strong style={{ fontFamily: 'monospace' }}>#{action.id}</strong>
                        </td>
                        <td>
                          <code>{action.actionType}</code>
                        </td>
                        <td>{action.ticketId ? `Ticket #${action.ticketId}` : '—'}</td>
                        <td>
                          <div>{action.actorName || action.actorEmail || 'System / Automation'}</div>
                          {action.actorEmail && action.actorName && (
                            <div style={{ fontSize: '11px', color: '#666666' }}>{action.actorEmail}</div>
                          )}
                        </td>
                        <td>
                          <span className={stateClass}>
                            {action.resultState}
                          </span>
                        </td>
                        <td>
                          <div style={{ maxWidth: '320px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={action.resultMessage || ''}>
                            {action.resultMessage || (action.resultState === 'Applied' ? 'Command applied successfully.' : '—')}
                          </div>
                        </td>
                        <td>{new Date(action.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</td>
                        <td>
                          <DefaultButton
                            text={isExpanded ? 'Hide' : 'Details'}
                            onClick={() => setExpandedActionId(isExpanded ? null : action.id)}
                            style={{ minWidth: '60px', height: '28px', padding: '0 8px', fontSize: '11px' }}
                          />
                        </td>
                      </tr>
                      {isExpanded && (
                        <tr className={styles.auditDetailRow}>
                          <td colSpan={8}>
                            <div className={styles.auditDetailContent}>
                              <div>
                                <p><strong>Operation ID:</strong> <code>{action.operationId}</code></p>
                                <p><strong>Action Type:</strong> <code>{action.actionType}</code></p>
                                <p><strong>Target Ticket:</strong> {action.ticketId ? `ITSR Ticket #${action.ticketId}` : 'None'}</p>
                              </div>
                              <div>
                                <p><strong>Actor Name:</strong> {action.actorName || 'N/A'}</p>
                                <p><strong>Actor Email:</strong> {action.actorEmail || 'N/A'}</p>
                                <p><strong>Execution Result:</strong> {action.resultState}</p>
                              </div>
                              <div>
                                {action.resolutionCode && (
                                  <p><strong>Resolution Code:</strong> <code>{action.resolutionCode}</code></p>
                                )}
                                {action.newImpact && (
                                  <p><strong>Assessed Impact:</strong> <code>{action.newImpact}</code></p>
                                )}
                                <p><strong>Message / Reason:</strong> {action.resultMessage || 'None'}</p>
                              </div>
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
