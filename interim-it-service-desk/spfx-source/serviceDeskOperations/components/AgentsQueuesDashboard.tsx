import * as React from 'react';
import { Icon, MessageBar, MessageBarType, SearchBox, Spinner } from '@fluentui/react';
import { AgentTicket, TicketService } from '../../serviceDesk/domain/tickets';

const CLOSED_STATUSES = new Set(['Closed', 'Resolved', 'Rejected', 'Cancelled']);
const MONTHS = [
  { value: 'all', label: 'All Months' },
  { value: '0', label: 'January' },
  { value: '1', label: 'February' },
  { value: '2', label: 'March' },
  { value: '3', label: 'April' },
  { value: '4', label: 'May' },
  { value: '5', label: 'June' },
  { value: '6', label: 'July' },
  { value: '7', label: 'August' },
  { value: '8', label: 'September' },
  { value: '9', label: 'October' },
  { value: '10', label: 'November' },
  { value: '11', label: 'December' },
];

const TEAM_NAME_MAP: Record<number, string> = {
  13: 'IT Support',
  21: 'Application Support',
  37: 'Database Administration',
  48: 'Governance & Administration',
  58: 'DevSecOps & Information Security',
  61: 'Product Engineering',
};

function teamDisplayName(id: number, fallback?: string): string {
  if (TEAM_NAME_MAP[id]) return TEAM_NAME_MAP[id];
  if (fallback && !/^Team \d+$/i.test(fallback) && fallback !== 'Pilot Support') return fallback;
  return id === 0 ? 'Unassigned Queue' : `Team ${id}`;
}

function getInitials(name: string): string {
  const parts = (name || 'A').trim().split(/\s+/).filter(Boolean);
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
}

function formatDuration(hours: number | undefined): string {
  if (hours === undefined || Number.isNaN(hours)) return '—';
  const totalMinutes = Math.max(0, Math.round(hours * 60));
  if (totalMinutes < 60) return `${totalMinutes}m`;
  const h = Math.floor(totalMinutes / 60);
  const m = totalMinutes % 60;
  return m > 0 ? `${h}h ${m}m` : `${h}h`;
}

function handlingHours(t: AgentTicket): number | undefined {
  if (!CLOSED_STATUSES.has(t.status) || !t.resolvedAt) return undefined;
  const start = new Date(t.created).getTime();
  const end = new Date(t.resolvedAt).getTime();
  const paused = Math.max(0, (t.slaPausedTotalSeconds || 0) * 1000);
  if (Number.isNaN(start) || Number.isNaN(end) || end < start) return undefined;
  return Math.max(0, end - start - paused) / (1000 * 60 * 60);
}

function isSlaBreached(t: AgentTicket, now: number): boolean {
  if (CLOSED_STATUSES.has(t.status)) return false;
  const ageHours = (now - new Date(t.created).getTime()) / (1000 * 60 * 60);
  if (t.priority === 'P1' && ageHours > 2) return true;
  if (t.priority === 'P2' && ageHours > 4) return true;
  if (t.priority === 'P3' && ageHours > 16) return true;
  return false;
}

interface AgentProfile {
  key: string;
  name: string;
  tickets: AgentTicket[];
  totalCovered: number;
  active: number;
  resolvedClosed: number;
  avgHandlingHours: number | undefined;
  slaBreached: number;
}

function buildAgentProfiles(tickets: AgentTicket[], now: number): AgentProfile[] {
  const map = new Map<string, AgentProfile & { hSum: number; hCount: number }>();
  for (const t of tickets) {
    if (!t.assignedToId) continue;
    const key = String(t.assignedToId);
    let entry = map.get(key);
    if (!entry) {
      entry = {
        key,
        name: t.assignedToName || `Agent #${t.assignedToId}`,
        tickets: [],
        totalCovered: 0,
        active: 0,
        resolvedClosed: 0,
        avgHandlingHours: undefined,
        slaBreached: 0,
        hSum: 0,
        hCount: 0,
      };
      map.set(key, entry);
    }
    entry.tickets.push(t);
    entry.totalCovered += 1;
    if (CLOSED_STATUSES.has(t.status)) {
      entry.resolvedClosed += 1;
      const h = handlingHours(t);
      if (h !== undefined) {
        entry.hSum += h;
        entry.hCount += 1;
      }
    } else {
      entry.active += 1;
      if (isSlaBreached(t, now)) entry.slaBreached += 1;
    }
  }
  return Array.from(map.values())
    .map(e => ({
      key: e.key,
      name: e.name,
      tickets: e.tickets.sort((a, b) => new Date(b.created).getTime() - new Date(a.created).getTime()),
      totalCovered: e.totalCovered,
      active: e.active,
      resolvedClosed: e.resolvedClosed,
      avgHandlingHours: e.hCount > 0 ? e.hSum / e.hCount : undefined,
      slaBreached: e.slaBreached,
    }))
    .sort((a, b) => b.totalCovered - a.totalCovered || b.active - a.active || a.name.localeCompare(b.name));
}

export interface AgentsQueuesDashboardProps {
  service: TicketService;
  onOpenTicket?: (ticketId: number) => void;
}

export default function AgentsQueuesDashboard({ service, onOpenTicket }: AgentsQueuesDashboardProps): React.ReactElement {
  const [items, setItems] = React.useState<AgentTicket[]>([]);
  const [teams, setTeams] = React.useState<Array<{ id: number; name: string }>>([]);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState('');

  const [selectedQueue, setSelectedQueue] = React.useState<number | 'all'>('all');
  const [selectedYear, setSelectedYear] = React.useState<string>('all');
  const [selectedMonth, setSelectedMonth] = React.useState<string>('all');
  const [agentQuery, setAgentQuery] = React.useState('');
  const [selectedAgentKey, setSelectedAgentKey] = React.useState<string | undefined>(undefined);
  const [now] = React.useState(() => Date.now());

  const loadData = React.useCallback(async (): Promise<void> => {
    setLoading(true);
    setError('');
    try {
      const [queueItems, dirs] = await Promise.all([
        service.getTeamRequests(undefined, true),
        service.getQueueDirectories ? service.getQueueDirectories().then(list => list.map(d => ({ id: d.id, name: d.title }))).catch(() => [] as Array<{ id: number; name: string }>) : Promise.resolve([] as Array<{ id: number; name: string }>),
      ]);
      setItems(queueItems);
      setTeams(dirs);
    } catch {
      setError('Could not load agent and queue performance data. Please refresh and try again.');
    } finally {
      setLoading(false);
    }
  }, [service]);

  React.useEffect(() => {
    loadData().catch(() => undefined);
  }, [loadData]);

  const availableYears = React.useMemo(() => {
    const yrs = new Set<string>();
    for (const t of items) {
      const d = new Date(t.created);
      if (!Number.isNaN(d.getTime())) yrs.add(String(d.getFullYear()));
    }
    return Array.from(yrs).sort((a, b) => Number(b) - Number(a));
  }, [items]);

  const timeFilteredItems = React.useMemo(() => {
    return items.filter(t => {
      const d = new Date(t.created);
      if (Number.isNaN(d.getTime())) return true;
      if (selectedYear !== 'all' && String(d.getFullYear()) !== selectedYear) return false;
      if (selectedMonth !== 'all' && String(d.getMonth()) !== selectedMonth) return false;
      return true;
    });
  }, [items, selectedYear, selectedMonth]);

  const queueList = React.useMemo(() => {
    const map = new Map<number, { id: number; name: string; count: number }>();
    for (const dir of teams) {
      map.set(dir.id, { id: dir.id, name: teamDisplayName(dir.id, dir.name), count: 0 });
    }
    for (const t of timeFilteredItems) {
      const id = t.teamId || 0;
      const existing = map.get(id);
      if (existing) {
        existing.count += 1;
      } else {
        map.set(id, { id, name: teamDisplayName(id), count: 1 });
      }
    }
    return Array.from(map.values()).sort((a, b) => a.name.localeCompare(b.name));
  }, [teams, timeFilteredItems]);

  const queueScopedItems = React.useMemo(() => {
    if (selectedQueue === 'all') return timeFilteredItems;
    return timeFilteredItems.filter(t => t.teamId === selectedQueue || t.escalatedTeamId === selectedQueue);
  }, [timeFilteredItems, selectedQueue]);

  const allAgents = React.useMemo(() => buildAgentProfiles(queueScopedItems, now), [queueScopedItems, now]);

  const filteredAgents = React.useMemo(() => {
    const q = agentQuery.trim().toLowerCase();
    if (!q) return allAgents;
    return allAgents.filter(a => a.name.toLowerCase().includes(q));
  }, [allAgents, agentQuery]);

  React.useEffect(() => {
    if (filteredAgents.length === 0) {
      setSelectedAgentKey(undefined);
    } else if (!selectedAgentKey || !filteredAgents.some(a => a.key === selectedAgentKey)) {
      setSelectedAgentKey(filteredAgents[0].key);
    }
  }, [filteredAgents, selectedAgentKey]);

  const selectedAgent = React.useMemo(
    () => filteredAgents.find(a => a.key === selectedAgentKey),
    [filteredAgents, selectedAgentKey]
  );

  const queueSummary = React.useMemo(() => {
    let active = 0;
    let resolvedClosed = 0;
    let hSum = 0;
    let hCount = 0;
    let slaBreached = 0;
    for (const t of queueScopedItems) {
      if (CLOSED_STATUSES.has(t.status)) {
        resolvedClosed += 1;
        const h = handlingHours(t);
        if (h !== undefined) {
          hSum += h;
          hCount += 1;
        }
      } else {
        active += 1;
        if (isSlaBreached(t, now)) slaBreached += 1;
      }
    }
    return {
      totalCovered: queueScopedItems.length,
      active,
      resolvedClosed,
      avgHandlingHours: hCount > 0 ? hSum / hCount : undefined,
      slaBreached,
    };
  }, [queueScopedItems, now]);

  if (loading) {
    return (
      <div style={{ padding: 48, textAlign: 'center' }}>
        <Spinner label="Loading agent profiles and queue metrics…" />
      </div>
    );
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      {/* Header & Period Filter Bar */}
      <div style={{
        display: 'flex',
        flexWrap: 'wrap',
        justifyContent: 'space-between',
        alignItems: 'center',
        gap: 12,
        background: '#ffffff',
        border: '1px solid #e1dfdd',
        borderRadius: 10,
        padding: '14px 18px',
        boxShadow: '0 1px 3px rgba(0,0,0,0.04)',
      }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 17, fontWeight: 700, color: '#201f1e' }}>Agents &amp; Queues Scorecard</h2>
          <div style={{ fontSize: 12, color: '#605e5c', marginTop: 2 }}>
            Workload distribution, handling times, and assigned tickets by support queue and period.
          </div>
        </div>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10, alignItems: 'center' }}>
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, fontWeight: 600, color: '#323130' }}>
            Year
            <select
              value={selectedYear}
              onChange={e => setSelectedYear(e.target.value)}
              style={{
                padding: '6px 10px',
                borderRadius: 6,
                border: '1px solid #8a8886',
                fontSize: 12,
                background: '#fff',
                color: '#201f1e',
              }}
            >
              <option value="all">All Years</option>
              {availableYears.map(y => <option key={y} value={y}>{y}</option>)}
            </select>
          </label>
          <label style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 12, fontWeight: 600, color: '#323130' }}>
            Month
            <select
              value={selectedMonth}
              onChange={e => setSelectedMonth(e.target.value)}
              style={{
                padding: '6px 10px',
                borderRadius: 6,
                border: '1px solid #8a8886',
                fontSize: 12,
                background: '#fff',
                color: '#201f1e',
              }}
            >
              {MONTHS.map(m => <option key={m.value} value={m.value}>{m.label}</option>)}
            </select>
          </label>
          <div style={{ width: 200 }}>
            <SearchBox
              placeholder="Search agent..."
              value={agentQuery}
              onChange={(_, v) => setAgentQuery(v || '')}
            />
          </div>
        </div>
      </div>

      {/* Queue Tabs Strip */}
      <div
        role="tablist"
        aria-label="Support queues"
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          gap: 8,
          borderBottom: '1px solid #e1dfdd',
          paddingBottom: 10,
        }}
      >
        <button
          type="button"
          role="tab"
          aria-selected={selectedQueue === 'all'}
          onClick={() => setSelectedQueue('all')}
          style={{
            padding: '7px 14px',
            borderRadius: 999,
            border: selectedQueue === 'all' ? '1px solid #0078d4' : '1px solid #d2d0ce',
            background: selectedQueue === 'all' ? '#0078d4' : '#ffffff',
            color: selectedQueue === 'all' ? '#ffffff' : '#323130',
            fontSize: 12,
            fontWeight: 600,
            cursor: 'pointer',
            display: 'inline-flex',
            alignItems: 'center',
            gap: 6,
          }}
        >
          <span>All Queues</span>
          <span style={{
            padding: '1px 7px',
            borderRadius: 999,
            fontSize: 11,
            background: selectedQueue === 'all' ? 'rgba(255,255,255,0.22)' : '#f3f2f1',
          }}>{timeFilteredItems.length}</span>
        </button>
        {queueList.map(q => {
          const active = selectedQueue === q.id;
          return (
            <button
              key={q.id}
              type="button"
              role="tab"
              aria-selected={active}
              onClick={() => setSelectedQueue(q.id)}
              style={{
                padding: '7px 14px',
                borderRadius: 999,
                border: active ? '1px solid #0078d4' : '1px solid #d2d0ce',
                background: active ? '#0078d4' : '#ffffff',
                color: active ? '#ffffff' : '#323130',
                fontSize: 12,
                fontWeight: 600,
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
              }}
            >
              <span>{q.name}</span>
              <span style={{
                padding: '1px 7px',
                borderRadius: 999,
                fontSize: 11,
                background: active ? 'rgba(255,255,255,0.22)' : '#f3f2f1',
              }}>{q.count}</span>
            </button>
          );
        })}
      </div>

      {/* Selected Queue Summary KPIs */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(160px, 1fr))', gap: 12 }}>
        {[
          { label: 'Total Tickets Covered', value: queueSummary.totalCovered, color: '#201f1e' },
          { label: 'Active Backlog', value: queueSummary.active, color: '#005a9e' },
          { label: 'Resolved / Closed', value: queueSummary.resolvedClosed, color: '#107c10' },
          { label: 'Avg Handling Time', value: formatDuration(queueSummary.avgHandlingHours), color: '#323130' },
          { label: 'SLA Breached', value: queueSummary.slaBreached, color: queueSummary.slaBreached > 0 ? '#a80000' : '#605e5c' },
        ].map(k => (
          <div key={k.label} style={{
            background: '#ffffff',
            border: '1px solid #e1dfdd',
            borderRadius: 10,
            padding: '12px 16px',
            boxShadow: '0 1px 2px rgba(0,0,0,0.03)',
          }}>
            <div style={{ fontSize: 11, fontWeight: 600, color: '#605e5c', textTransform: 'uppercase', letterSpacing: 0.4 }}>{k.label}</div>
            <div style={{ fontSize: 22, fontWeight: 700, color: k.color, marginTop: 4, fontVariantNumeric: 'tabular-nums' }}>{k.value}</div>
          </div>
        ))}
      </div>

      {/* Master-Detail Split: Agents List (Left) | Agent Scorecard & Assigned Tickets (Right) */}
      <div style={{ display: 'grid', gridTemplateColumns: 'minmax(280px, 340px) 1fr', gap: 16, alignItems: 'start' }}>
        {/* Left: Agent Cards */}
        <div style={{
          background: '#ffffff',
          border: '1px solid #e1dfdd',
          borderRadius: 10,
          padding: 12,
          display: 'flex',
          flexDirection: 'column',
          gap: 8,
          maxHeight: 620,
          overflowY: 'auto',
          overscrollBehavior: 'contain',
        }}>
          <div style={{ fontSize: 11, fontWeight: 700, color: '#605e5c', textTransform: 'uppercase', padding: '2px 4px' }}>
            Agents ({filteredAgents.length})
          </div>
          {filteredAgents.length === 0 ? (
            <div style={{ padding: '24px 8px', textAlign: 'center', fontSize: 12, color: '#605e5c' }}>
              No assigned agents match this queue and period.
            </div>
          ) : (
            filteredAgents.map(agent => {
              const isSelected = agent.key === selectedAgentKey;
              return (
                <button
                  key={agent.key}
                  type="button"
                  onClick={() => setSelectedAgentKey(agent.key)}
                  style={{
                    width: '100%',
                    textAlign: 'left',
                    padding: '10px 12px',
                    borderRadius: 8,
                    border: isSelected ? '1px solid #0078d4' : '1px solid #edebe9',
                    background: isSelected ? '#eff6fc' : '#ffffff',
                    cursor: 'pointer',
                    display: 'flex',
                    alignItems: 'center',
                    gap: 10,
                  }}
                >
                  <div style={{
                    width: 36,
                    height: 36,
                    borderRadius: '50%',
                    background: isSelected ? '#0078d4' : '#1f4e79',
                    color: '#ffffff',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    fontSize: 12,
                    fontWeight: 700,
                    flexShrink: 0,
                  }}>
                    {getInitials(agent.name)}
                  </div>
                  <div style={{ minWidth: 0, flex: 1 }}>
                    <div style={{ fontSize: 13, fontWeight: 700, color: '#201f1e', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                      {agent.name}
                    </div>
                    <div style={{ fontSize: 11, color: '#605e5c', marginTop: 2, fontVariantNumeric: 'tabular-nums' }}>
                      {agent.totalCovered} covered · {agent.active} active · {formatDuration(agent.avgHandlingHours)} avg
                    </div>
                  </div>
                  {agent.slaBreached > 0 && (
                    <span style={{
                      fontSize: 10,
                      fontWeight: 700,
                      color: '#a80000',
                      background: '#fde7e9',
                      borderRadius: 999,
                      padding: '2px 7px',
                      flexShrink: 0,
                    }}>
                      {agent.slaBreached} SLA
                    </span>
                  )}
                </button>
              );
            })
          )}
        </div>

        {/* Right: Selected Agent Scorecard & Tickets */}
        <div style={{
          background: '#ffffff',
          border: '1px solid #e1dfdd',
          borderRadius: 10,
          padding: 18,
          boxShadow: '0 1px 3px rgba(0,0,0,0.04)',
          minHeight: 340,
        }}>
          {!selectedAgent ? (
            <div style={{ padding: 48, textAlign: 'center', color: '#605e5c', fontSize: 13 }}>
              <Icon iconName="ContactCard" style={{ fontSize: 28, marginBottom: 8, display: 'block', color: '#a19f9d' }} />
              Select an agent on the left to inspect their scorecard and assigned tickets.
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 12, borderBottom: '1px solid #edebe9', paddingBottom: 14 }}>
                <div style={{
                  width: 44,
                  height: 44,
                  borderRadius: '50%',
                  background: '#1f4e79',
                  color: '#ffffff',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  fontSize: 15,
                  fontWeight: 700,
                }}>
                  {getInitials(selectedAgent.name)}
                </div>
                <div style={{ flex: 1 }}>
                  <div style={{ fontSize: 16, fontWeight: 700, color: '#201f1e' }}>{selectedAgent.name}</div>
                  <div style={{ fontSize: 12, color: '#605e5c' }}>
                    {selectedQueue === 'all' ? 'All Queues' : (queueList.find(q => q.id === selectedQueue)?.name || `Team ${selectedQueue}`)}
                    {' · '}
                    {selectedYear === 'all' ? 'All Years' : selectedYear}
                    {' · '}
                    {MONTHS.find(m => m.value === selectedMonth)?.label}
                  </div>
                </div>
              </div>

              {/* Agent KPI Tiles */}
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(120px, 1fr))', gap: 10 }}>
                {[
                  { label: 'Total Covered', value: selectedAgent.totalCovered, color: '#201f1e' },
                  { label: 'Active', value: selectedAgent.active, color: '#005a9e' },
                  { label: 'Resolved / Closed', value: selectedAgent.resolvedClosed, color: '#107c10' },
                  { label: 'Avg Handling', value: formatDuration(selectedAgent.avgHandlingHours), color: '#323130' },
                  { label: 'SLA Breached', value: selectedAgent.slaBreached, color: selectedAgent.slaBreached > 0 ? '#a80000' : '#605e5c' },
                ].map(tile => (
                  <div key={tile.label} style={{ background: '#f8f8f7', border: '1px solid #edebe9', borderRadius: 8, padding: '10px 12px' }}>
                    <div style={{ fontSize: 10, fontWeight: 600, color: '#605e5c', textTransform: 'uppercase' }}>{tile.label}</div>
                    <div style={{ fontSize: 18, fontWeight: 700, color: tile.color, marginTop: 2, fontVariantNumeric: 'tabular-nums' }}>{tile.value}</div>
                  </div>
                ))}
              </div>

              {/* Assigned Tickets Table */}
              <div>
                <div style={{ fontSize: 13, fontWeight: 700, color: '#201f1e', marginBottom: 8 }}>
                  Assigned Tickets ({selectedAgent.tickets.length})
                </div>
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
                    <thead>
                      <tr style={{ background: '#f3f2f1', textAlign: 'left', color: '#323130' }}>
                        <th style={{ padding: '8px 10px', borderBottom: '1px solid #e1dfdd' }}>Reference</th>
                        <th style={{ padding: '8px 10px', borderBottom: '1px solid #e1dfdd' }}>Subject</th>
                        <th style={{ padding: '8px 10px', borderBottom: '1px solid #e1dfdd' }}>Priority</th>
                        <th style={{ padding: '8px 10px', borderBottom: '1px solid #e1dfdd' }}>Status</th>
                        <th style={{ padding: '8px 10px', borderBottom: '1px solid #e1dfdd' }}>Created</th>
                        <th style={{ padding: '8px 10px', borderBottom: '1px solid #e1dfdd', textAlign: 'right' }}>Handling</th>
                      </tr>
                    </thead>
                    <tbody>
                      {selectedAgent.tickets.map(t => {
                        const breached = isSlaBreached(t, now);
                        return (
                          <tr
                            key={t.id}
                            onClick={() => { if (onOpenTicket) onOpenTicket(t.id); }}
                            style={{
                              borderBottom: '1px solid #f3f2f1',
                              cursor: onOpenTicket ? 'pointer' : 'default',
                            }}
                          >
                            <td style={{ padding: '8px 10px', fontWeight: 600, color: '#0078d4', whiteSpace: 'nowrap' }}>
                              {t.ticketNumber}
                              {breached && (
                                <span style={{ marginLeft: 6, fontSize: 10, color: '#a80000', fontWeight: 700 }}>SLA</span>
                              )}
                            </td>
                            <td style={{ padding: '8px 10px', color: '#201f1e' }}>{t.subject}</td>
                            <td style={{ padding: '8px 10px', whiteSpace: 'nowrap' }}>{t.priority}</td>
                            <td style={{ padding: '8px 10px', whiteSpace: 'nowrap' }}>{t.status}</td>
                            <td style={{ padding: '8px 10px', whiteSpace: 'nowrap', color: '#605e5c' }}>
                              {new Date(t.created).toLocaleDateString()}
                            </td>
                            <td style={{ padding: '8px 10px', textAlign: 'right', whiteSpace: 'nowrap', fontVariantNumeric: 'tabular-nums' }}>
                              {formatDuration(handlingHours(t))}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
