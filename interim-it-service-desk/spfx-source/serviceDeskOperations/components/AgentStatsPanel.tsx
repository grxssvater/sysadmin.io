import * as React from 'react';
import { AgentTicket } from '../../serviceDesk/domain/tickets';

export interface AgentStatsRow {
  key: string;
  name: string;
  totalAssigned: number;
  active: number;
  resolvedClosed: number;
  avgHandlingHours: number | undefined;
  slaBreached: number;
}

const CLOSED_STATUSES = new Set(['Closed', 'Resolved', 'Rejected', 'Cancelled']);

function formatDuration(hours: number | undefined): string {
  if (hours === undefined || Number.isNaN(hours)) return '—';
  const totalMinutes = Math.max(0, Math.round(hours * 60));
  if (totalMinutes < 60) return `${totalMinutes}m`;
  const h = Math.floor(totalMinutes / 60);
  const m = totalMinutes % 60;
  return m > 0 ? `${h}h ${m}m` : `${h}h`;
}

export function computeAgentStats(tickets: AgentTicket[], now: number): AgentStatsRow[] {
  const map = new Map<string, {
    key: string;
    name: string;
    totalAssigned: number;
    active: number;
    resolvedClosed: number;
    handlingSumMs: number;
    handlingCount: number;
    slaBreached: number;
  }>();

  for (const t of tickets) {
    if (!t.assignedToId) continue;
    const key = String(t.assignedToId);
    let row = map.get(key);
    if (!row) {
      row = {
        key,
        name: t.assignedToName || `Agent #${t.assignedToId}`,
        totalAssigned: 0,
        active: 0,
        resolvedClosed: 0,
        handlingSumMs: 0,
        handlingCount: 0,
        slaBreached: 0,
      };
      map.set(key, row);
    }

    row.totalAssigned += 1;
    const isClosed = CLOSED_STATUSES.has(t.status);
    if (isClosed) {
      row.resolvedClosed += 1;
      if (t.resolvedAt) {
        const startMs = new Date(t.created).getTime();
        const endMs = new Date(t.resolvedAt).getTime();
        const pausedMs = Math.max(0, (t.slaPausedTotalSeconds || 0) * 1000);
        if (!Number.isNaN(startMs) && !Number.isNaN(endMs) && endMs >= startMs) {
          row.handlingSumMs += Math.max(0, endMs - startMs - pausedMs);
          row.handlingCount += 1;
        }
      }
    } else {
      row.active += 1;
      const ageHours = (now - new Date(t.created).getTime()) / (1000 * 60 * 60);
      const isBreached = (t.priority === 'P1' && ageHours > 2) || (t.priority === 'P2' && ageHours > 4) || (t.priority === 'P3' && ageHours > 16);
      if (isBreached) {
        row.slaBreached += 1;
      }
    }
  }

  return Array.from(map.values())
    .map(r => ({
      key: r.key,
      name: r.name,
      totalAssigned: r.totalAssigned,
      active: r.active,
      resolvedClosed: r.resolvedClosed,
      avgHandlingHours: r.handlingCount > 0 ? (r.handlingSumMs / r.handlingCount) / (1000 * 60 * 60) : undefined,
      slaBreached: r.slaBreached,
    }))
    .sort((a, b) => b.active - a.active || b.totalAssigned - a.totalAssigned || a.name.localeCompare(b.name));
}

export interface AgentStatsPanelProps {
  items: AgentTicket[];
  now: number;
  scopeLabel: string;
}

export default function AgentStatsPanel({ items, now, scopeLabel }: AgentStatsPanelProps): React.ReactElement {
  const rows = React.useMemo(() => computeAgentStats(items, now), [items, now]);

  return (
    <div
      style={{
        marginBottom: 14,
        background: '#ffffff',
        border: '1px solid #edebe9',
        borderRadius: 10,
        padding: '14px 16px',
        boxShadow: '0 1px 3px rgba(0, 0, 0, 0.04)',
      }}
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 10 }}>
        <div>
          <div style={{ fontSize: 13, fontWeight: 700, color: '#201f1e' }}>Agent Performance &amp; Workload</div>
          <div style={{ fontSize: 11, color: '#605e5c' }}>
            Scoped to: <strong>{scopeLabel}</strong> · Handling time excludes paused SLA time
          </div>
        </div>
        <span style={{ fontSize: 11, color: '#605e5c' }}>{rows.length} agent(s)</span>
      </div>

      {rows.length === 0 ? (
        <div style={{ fontSize: 12, color: '#605e5c', padding: '8px 0' }}>
          No assigned tickets in the selected queue.
        </div>
      ) : (
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
            <thead>
              <tr style={{ background: '#f3f2f1', textAlign: 'left', color: '#323130' }}>
                <th style={{ padding: '7px 10px', fontWeight: 600, borderBottom: '1px solid #e1dfdd' }}>Agent</th>
                <th style={{ padding: '7px 10px', fontWeight: 600, borderBottom: '1px solid #e1dfdd', textAlign: 'right' }}>Assigned</th>
                <th style={{ padding: '7px 10px', fontWeight: 600, borderBottom: '1px solid #e1dfdd', textAlign: 'right' }}>Active</th>
                <th style={{ padding: '7px 10px', fontWeight: 600, borderBottom: '1px solid #e1dfdd', textAlign: 'right' }}>Resolved / Closed</th>
                <th style={{ padding: '7px 10px', fontWeight: 600, borderBottom: '1px solid #e1dfdd', textAlign: 'right' }}>Avg Handling Time</th>
                <th style={{ padding: '7px 10px', fontWeight: 600, borderBottom: '1px solid #e1dfdd', textAlign: 'right' }}>SLA Breached</th>
              </tr>
            </thead>
            <tbody>
              {rows.map(row => (
                <tr key={row.key} style={{ borderBottom: '1px solid #f3f2f1' }}>
                  <td style={{ padding: '7px 10px', fontWeight: 600, color: '#201f1e' }}>{row.name}</td>
                  <td style={{ padding: '7px 10px', textAlign: 'right' }}>{row.totalAssigned}</td>
                  <td style={{ padding: '7px 10px', textAlign: 'right', color: row.active > 0 ? '#005a9e' : '#605e5c', fontWeight: row.active > 0 ? 600 : 400 }}>{row.active}</td>
                  <td style={{ padding: '7px 10px', textAlign: 'right', color: '#107c10' }}>{row.resolvedClosed}</td>
                  <td style={{ padding: '7px 10px', textAlign: 'right', color: '#323130' }}>{formatDuration(row.avgHandlingHours)}</td>
                  <td style={{ padding: '7px 10px', textAlign: 'right', color: row.slaBreached > 0 ? '#a80000' : '#605e5c', fontWeight: row.slaBreached > 0 ? 700 : 400 }}>{row.slaBreached}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
