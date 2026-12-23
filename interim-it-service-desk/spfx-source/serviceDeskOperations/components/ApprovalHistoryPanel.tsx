import * as React from 'react';
import { Icon } from '@fluentui/react';
import { AgentTicket } from '../../serviceDesk/domain/tickets';
import { parseDataHandlingFromDescription } from '../../serviceDesk/domain/dataHandling';
import { parseChangeRequestPayload } from '../../serviceDesk/domain/changeRequest';

interface AuditRow {
  role: string;
  actor: string;
  decision: string;
  timestamp?: string;
  notes?: string;
}

export default function ApprovalHistoryPanel({ ticket }: { ticket: AgentTicket }): React.ReactElement | null {
  const rows: AuditRow[] = [];

  if (ticket.categoryCode === 'DATAHANDLING') {
    const dh = parseDataHandlingFromDescription(ticket.description);
    if (dh?.approvals?.length) {
      for (const a of dh.approvals) {
        rows.push({
          role: a.role,
          actor: a.approverName ? `${a.approverName} (${a.approverEmail})` : a.approverEmail,
          decision: a.decision || 'Pending',
          timestamp: a.decidedAt,
          notes: a.conditions
        });
      }
    }
  } else if (ticket.categoryCode === 'CHANGEREQUEST') {
    const cr = ticket.changeRequest || parseChangeRequestPayload(ticket.changeRequestPayload);
    if (cr?.decisions?.length) {
      for (const d of cr.decisions) {
        rows.push({
          role: d.roleTitle || 'Change Authority',
          actor: d.approverName ? `${d.approverName} (${d.approverEmail})` : d.approverEmail,
          decision: d.status || 'Recorded',
          timestamp: d.decidedAt,
          notes: d.comments
        });
      }
    }
    if (cr?.approvals?.length) {
      for (const a of cr.approvals) {
        if (!rows.some(r => r.role === a.roleTitle && r.actor.includes(a.approverEmail))) {
          rows.push({
            role: a.roleTitle || 'CAB Approver',
            actor: a.approverName ? `${a.approverName} (${a.approverEmail})` : a.approverEmail,
            decision: a.status || 'Pending',
            timestamp: a.decidedAt,
            notes: a.comments
          });
        }
      }
    }
  } else if (ticket.managerEmail || ticket.status === 'Pending Approval') {
    const isCloud = ['CLOUDPROVISIONING', 'CLOUDINFRA', 'DBA', 'DEVOPS', 'DEVSECOPS'].indexOf(ticket.categoryCode || '') >= 0;
    rows.push({
      role: isCloud ? 'Cloud Approver' : 'Line Manager',
      actor: ticket.managerEmail || 'Assigned Approver',
      decision: ticket.status === 'Pending Approval' ? 'Pending' : ticket.status === 'Rejected' ? 'Rejected' : 'Approved',
      notes: undefined
    });
  }

  if (rows.length === 0) return null;

  return (
    <section aria-label="Approval Audit History" style={{ marginTop: 12, padding: 12, border: '1px solid #cbd5e1', borderRadius: 6, background: '#f8fafc' }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 700, fontSize: 13, color: '#003366', marginBottom: 8 }}>
        <Icon iconName="Shield" style={{ fontSize: 14 }} />
        Approval Audit History
      </div>
      <div style={{ display: 'grid', gap: 6 }}>
        {rows.map((r, i) => {
          const isApproved = r.decision === 'Approved';
          const isRejected = r.decision === 'Rejected';
          const badgeColor = isApproved ? '#107c10' : isRejected ? '#d13438' : '#b45309';
          const badgeBg = isApproved ? '#eff9ef' : isRejected ? '#fde7e9' : '#fff4ce';
          return (
            <div key={`${r.role}-${i}`} style={{ padding: '6px 8px', background: '#ffffff', border: '1px solid #e2e8f0', borderRadius: 4, fontSize: 12 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                <span><strong>{r.role}</strong> · {r.actor}</span>
                <span style={{ padding: '1px 8px', borderRadius: 10, fontWeight: 600, fontSize: 11, color: badgeColor, background: badgeBg }}>
                  {r.decision}
                </span>
              </div>
              {r.timestamp && (
                <div style={{ color: '#64748b', fontSize: 11, marginTop: 2 }}>
                  Decided: {new Date(r.timestamp).toLocaleString()}
                </div>
              )}
              {r.notes && (
                <div style={{ color: '#334155', fontSize: 11, marginTop: 2 }}>
                  Notes / Conditions: {r.notes}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </section>
  );
}
