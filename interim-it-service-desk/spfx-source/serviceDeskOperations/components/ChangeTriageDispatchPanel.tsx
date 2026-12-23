import RfcPeople from '../../serviceDesk/components/RfcPeople';
import { DirectoryUser } from '../../serviceDesk/domain/tickets';
import RfcReview from '../../serviceDesk/components/RfcReview';
import RfcEvidencePanel from './RfcEvidencePanel';
import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  Spinner,
  TextField
} from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import {
  AgentTicket,
  ApprovalItem,
  AssignmentAgent,
  QueueDirectoryEntry,
  TicketService
} from '../../serviceDesk/domain/tickets';
import {
  CAB_STAKEHOLDER_PRESETS,
  ChangeApprovalSignOffRow,
  ChangeExecutionDiscipline,
  ChangeRequestDetails,
  changeExecutionQueues,
  parseChangeRequestPayload,
  serializeChangeRequestPayload
} from '../../serviceDesk/domain/changeRequest';

export interface IChangeTriageDispatchPanelProps {
  service: TicketService;
  ticket: AgentTicket | ApprovalItem;
  currentUserEmail?: string;
  currentUserName?: string;
  onUpdated: () => Promise<void>;
}

export default function ChangeTriageDispatchPanel({
  service,
  ticket,
  currentUserEmail,
  currentUserName,
  onUpdated
}: IChangeTriageDispatchPanelProps): React.ReactElement | undefined {
  const details: ChangeRequestDetails | undefined = React.useMemo(
    () => ticket.changeRequest || parseChangeRequestPayload(ticket.changeRequestPayload),
    [ticket.changeRequest, ticket.changeRequestPayload]
  );

  const [queues, setQueues] = React.useState<QueueDirectoryEntry[]>([]);
  const [selectedQueueCode, setSelectedQueueCode] = React.useState<ChangeExecutionDiscipline>(
    details?.suggestedDiscipline || 'CLOUDINFRA'
  );
  const [queueMembers, setQueueMembers] = React.useState<AssignmentAgent[]>([]);
  const [loadingMembers, setLoadingMembers] = React.useState(false);
  const [selectedAgentId, setSelectedAgentId] = React.useState<number | undefined>();

  // Completeness checks
  const [chkAttachments, setChkAttachments] = React.useState(Boolean(details?.complianceReview?.checkedAttachments));
  const [chkRisk, setChkRisk] = React.useState(Boolean(details?.complianceReview?.checkedRisk));
  const [chkTesting, setChkTesting] = React.useState(Boolean(details?.complianceReview?.checkedTesting));
  const [chkRollback, setChkRollback] = React.useState(Boolean(details?.complianceReview?.checkedRollback));
  React.useEffect(() => {
    setChkAttachments(false);
    setChkRisk(false);
    setChkTesting(false);
    setChkRollback(false);
  }, [ticket.id, ticket.rfcReview]);
  const [dispatchNotes, setDispatchNotes] = React.useState('');

  // Path B: CAB meeting & executive sign-offs
  const [cabDate, setCabDate] = React.useState(() => details?.scheduledDate || new Date().toISOString().slice(0, 10));
  const [cabStartTime, setCabStartTime] = React.useState('14:00');
  const [cabDurationMins, setCabDurationMins] = React.useState(60);
  const [selectedStakeholders, setSelectedStakeholders] = React.useState<string[]>([]);
  const [extraMembers, setExtraMembers] = React.useState<DirectoryUser[]>([]);
  const [cabAgendaNotes, setCabAgendaNotes] = React.useState('');

  const [busy, setBusy] = React.useState(false);
  const [feedback, setFeedback] = React.useState<{ type: MessageBarType; text: string }>();

  React.useEffect(() => {
    service.getQueueDirectories?.().then(setQueues).catch(() => setQueues([]));
  }, [service]);

  const targetQueueEntry = React.useMemo(
    () => queues.find(q => q.code === selectedQueueCode),
    [queues, selectedQueueCode]
  );

  React.useEffect(() => {
    if (!targetQueueEntry?.id) {
      setQueueMembers([]);
      setSelectedAgentId(undefined);
      return;
    }
    setLoadingMembers(true);
    service.getQueueMembers?.(targetQueueEntry.id)
      .then(members => {
        const reqId = (ticket as AgentTicket).requesterId;
        const eligible = members.filter(m => m.id !== reqId);
        setQueueMembers(eligible);
        setSelectedAgentId(undefined);
        setLoadingMembers(false);
      })
      .catch(() => {
        setQueueMembers([]);
        setLoadingMembers(false);
      });
  }, [service, targetQueueEntry?.id, (ticket as AgentTicket).requesterId]);

  if (ticket.categoryCode !== 'CHANGEREQUEST' || ticket.status !== 'Pending Approval') {
    return undefined;
  }

  const toggleStakeholder = (key: string, checked?: boolean): void => {
    setSelectedStakeholders(prev => checked ? (prev.indexOf(key) >= 0 ? prev : [...prev, key]) : prev.filter(k => k !== key));
  };

  const resolveSelectedStakeholders = (): { roleTitle: string; approverName: string; approverEmail: string }[] => {
    const list: { roleTitle: string; approverName: string; approverEmail: string }[] = [];
    for (const key of selectedStakeholders) {
      const preset = CAB_STAKEHOLDER_PRESETS.find(p => p.key === key);
      if (preset) {
        list.push({ roleTitle: preset.roleTitle, approverName: preset.name, approverEmail: preset.email });
      }
    }
    for (const user of extraMembers) {
      if (!list.some(entry => entry.approverEmail.toLowerCase() === user.email.toLowerCase())) {
        list.push({ roleTitle: 'Additional CAB / Subsidiary Stakeholder', approverName: user.name, approverEmail: user.email });
      }
    }
    return list;
  };

  const buildBasePayload = (): ChangeRequestDetails => ({
    ...(details || {}),
    complianceReview: {
      status: 'Verified',
      reviewerName: currentUserName || currentUserEmail || 'Signed-in governance reviewer',
      reviewerEmail: currentUserEmail || '',
      reviewedAt: new Date().toISOString(),
      notes: dispatchNotes.trim() || undefined,
      checkedAttachments: chkAttachments,
      checkedRisk: chkRisk,
      checkedTesting: chkTesting,
      checkedRollback: chkRollback
    }
  });

  const handleScheduleCabMeeting = async (): Promise<void> => {
    if (!currentUserEmail) {
      setFeedback({ type: MessageBarType.error, text: 'Your signed-in identity is unavailable. Refresh the page before submitting a governance action.' });
      return;
    }
    if (!service.scheduleCabMeeting) return;
    const stakeholders = resolveSelectedStakeholders();
    const attendeeEmails = Array.from(new Set(stakeholders.map(s => s.approverEmail)));
    if (!attendeeEmails.length) {
      setFeedback({ type: MessageBarType.error, text: 'Select at least one CAB member before scheduling the Teams meeting.' });
      return;
    }
    const startIso = `${cabDate}T${cabStartTime}:00+01:00`;
    const endDate = new Date(Date.parse(startIso) + cabDurationMins * 60000);
    const endIso = Number.isNaN(endDate.getTime()) ? startIso : endDate.toISOString();

    const nextPayload: ChangeRequestDetails = {
      ...buildBasePayload(),
      workflowStage: 'CabScheduled',
      cabMeeting: {
        requested: true,
        scheduledStartIso: startIso,
        scheduledEndIso: endIso,
        durationMinutes: cabDurationMins,
        attendeeEmails,
        scheduledBy: currentUserEmail || '',
        scheduledAt: new Date().toISOString(),
        agendaNotes: cabAgendaNotes.trim() || undefined
      }
    };

    setBusy(true);
    setFeedback(undefined);
    try {
      const opId = Guid.newGuid().toString();
      const receipt = await service.scheduleCabMeeting(
        ticket.id,
        ticket.version,
        {
          scheduledStartIso: startIso,
          scheduledEndIso: endIso,
          durationMinutes: cabDurationMins,
          attendeeEmails,
          agendaNotes: cabAgendaNotes.trim() || `CAB Review for ${ticket.ticketNumber}: ${details?.changeTitle || ticket.subject}`,
          updatedPayloadJson: serializeChangeRequestPayload(nextPayload)
        },
        opId
      );
      setFeedback({ type: MessageBarType.success, text: receipt.message || 'CAB Teams meeting request submitted to calendar orchestrator.' });
      await onUpdated();
    } catch (e) {
      setFeedback({ type: MessageBarType.error, text: e instanceof Error ? e.message : 'Failed to schedule CAB meeting.' });
    } finally {
      setBusy(false);
    }
  };

  const handleDispatchExecutiveApprovals = async (): Promise<void> => {
    if (!currentUserEmail) {
      setFeedback({ type: MessageBarType.error, text: 'Your signed-in identity is unavailable. Refresh the page before submitting a governance action.' });
      return;
    }
    if (!service.dispatchCabApprovals) return;
    const stakeholders = resolveSelectedStakeholders();
    if (!stakeholders.length) {
      setFeedback({ type: MessageBarType.error, text: 'Select at least one CAB executive to send approval cards.' });
      return;
    }
    const existingApprovals = buildBasePayload().approvals || [];
    const newApprovals: ChangeApprovalSignOffRow[] = stakeholders.map(s => {
      const existing = existingApprovals.find(a => a.approverEmail.toLowerCase() === s.approverEmail.toLowerCase());
      return existing || {
        roleTitle: s.roleTitle,
        approverName: s.approverName,
        approverEmail: s.approverEmail,
        status: 'Pending',
        verificationMethod: 'Awaiting Microsoft Teams / Outlook Approval'
      };
    });
    const nextPayload: ChangeRequestDetails = {
      ...buildBasePayload(),
      workflowStage: 'PendingExecutiveApproval',
      approvals: newApprovals
    };

    setBusy(true);
    setFeedback(undefined);
    try {
      const opId = Guid.newGuid().toString();
      const receipt = await service.dispatchCabApprovals(
        ticket.id,
        ticket.version,
        stakeholders,
        serializeChangeRequestPayload(nextPayload),
        dispatchNotes.trim(),
        opId
      );
      setFeedback({ type: MessageBarType.success, text: receipt.message || 'CAB executive approvals queued.' });
      await onUpdated();
    } catch (e) {
      setFeedback({ type: MessageBarType.error, text: e instanceof Error ? e.message : 'Failed to dispatch CAB approvals.' });
    } finally {
      setBusy(false);
    }
  };

  const handleApproveAndRoute = async (): Promise<void> => {
    if (!currentUserEmail) {
      setFeedback({ type: MessageBarType.error, text: 'Your signed-in identity is unavailable. Refresh the page before submitting a governance action.' });
      return;
    }
    if (!service.approveAndRouteChange) return;
    if (!targetQueueEntry?.id) {
      setFeedback({
        type: MessageBarType.error,
        text: `SharePoint group for queue ${selectedQueueCode} is not yet resolved. Ensure support team groups are provisioned.`
      });
      return;
    }
    const queueMeta = changeExecutionQueues.find(q => q.code === selectedQueueCode);
    const chosenAgent = queueMembers.find(m => m.id === selectedAgentId);

    const nextPayload: ChangeRequestDetails = {
      ...buildBasePayload(),
      workflowStage: chosenAgent ? 'InImplementation' : 'Approved',
      routedTeamCode: selectedQueueCode,
      routedTeamId: targetQueueEntry.id,
      routedTeamName: queueMeta?.label || targetQueueEntry.title,
      routedAgentId: chosenAgent?.id,
      routedAgentName: chosenAgent?.name,
      routedAt: new Date().toISOString(),
      routedBy: currentUserEmail || ''
    };

    setBusy(true);
    setFeedback(undefined);
    try {
      const opId = Guid.newGuid().toString();
      const receipt = await service.approveAndRouteChange(
        ticket.id,
        ticket.version,
        targetQueueEntry.id,
        chosenAgent?.id,
        serializeChangeRequestPayload(nextPayload),
        dispatchNotes.trim(),
        opId
      );
      setFeedback({ type: MessageBarType.success, text: receipt.message || 'Change Request approved and dispatched to queue.' });
      await onUpdated();
    } catch (e) {
      setFeedback({ type: MessageBarType.error, text: e instanceof Error ? e.message : 'Failed to approve and route change.' });
    } finally {
      setBusy(false);
    }
  };

  const agentOptions: IDropdownOption[] = [
    { key: '', text: 'Unassigned (Route to queue for team pickup)' },
    ...queueMembers.map(m => ({ key: String(m.id), text: `${m.name} (${m.email})` }))
  ];

  return (
    <div style={{ marginTop: 16, border: '1.5px solid #003366', borderRadius: 8, background: '#f8fafc', padding: 14 }}>
      <div style={{ fontWeight: 700, fontSize: 14, color: '#003366', marginBottom: 8 }}>
        Change Governance Triage, CAB Scheduling &amp; Queue Dispatch
      </div>

      {feedback && (
        <MessageBar messageBarType={feedback.type} style={{ marginBottom: 10 }} onDismiss={() => setFeedback(undefined)}>
          {feedback.text}
        </MessageBar>
      )}

      <div style={{ display: 'flex', flexWrap: 'wrap', gap: 14, marginBottom: 12, padding: 10, background: '#ffffff', borderRadius: 6, border: '1px solid #d3d3d3' }}>
        <Checkbox label="Required Attachments Verified (TDD / Risk / Test)" checked={chkAttachments} onChange={(_, c) => setChkAttachments(Boolean(c))} />
        <Checkbox label="Risk & Impact Acceptable" checked={chkRisk} onChange={(_, c) => setChkRisk(Boolean(c))} />
        <Checkbox label="Testing & Verification Complete" checked={chkTesting} onChange={(_, c) => setChkTesting(Boolean(c))} />
        <Checkbox label="Rollback Plan Validated" checked={chkRollback} onChange={(_, c) => setChkRollback(Boolean(c))} />
      </div>

      <RfcReview key={ticket.id} service={service} id={ticket.id} version={ticket.version} raw={ticket.rfcReview}
        refresh={onUpdated} governance checked={chkAttachments && chkRisk && chkTesting && chkRollback}
        canCorrect={details?.matrixManaged} primary={details?.primarySubsidiary} others={details?.affectedSubsidiaries} proposedType={details?.changeType} proposedRisk={details?.riskLevel} />
      <RfcEvidencePanel key={`ev-${ticket.id}`} service={service} id={ticket.id} version={ticket.version}
        status={ticket.status} rfcReview={ticket.rfcReview} refresh={onUpdated} />
      <Pivot aria-label="Change governance workflow actions">
        <PivotItem headerText="Path A: Approve & Route to Queue" itemIcon="Send">
          <div style={{ paddingTop: 12, display: 'grid', gap: 10 }}>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(230px, 1fr))', gap: 10 }}>
              <Dropdown
                label="Target Execution Queue"
                required
                selectedKey={selectedQueueCode}
                options={changeExecutionQueues.map(q => ({ key: q.code, text: `${q.label} (${q.defaultLead})` }))}
                onChange={(_, opt) => opt && setSelectedQueueCode(String(opt.key) as ChangeExecutionDiscipline)}
              />
              <div>
                <Dropdown
                  label="Assign Specific Engineer (Optional)"
                  selectedKey={selectedAgentId ? String(selectedAgentId) : ''}
                  disabled={loadingMembers}
                  options={agentOptions}
                  onChange={(_, opt) => setSelectedAgentId(opt?.key ? Number(opt.key) : undefined)}
                />
                {loadingMembers && <Spinner label="Loading queue members..." />}
              </div>
            </div>
            <TextField
              label="Governance / Routing Notes (Included in notification & Section 7)"
              multiline
              rows={2}
              placeholder="e.g. Approved following verification. Proceed within scheduled maintenance window."
              value={dispatchNotes}
              onChange={(_, v) => setDispatchNotes(v || '')}
            />
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10 }}>
              <PrimaryButton
                text={busy ? 'Dispatching...' : details?.matrixManaged ? 'Route authorized change' : 'Approve & Route to Queue'}
                iconProps={{ iconName: 'CheckMark' }}
                disabled={busy || (!!details?.matrixManaged && ticket.changeWorkflowStage !== 'Authorized')}
                onClick={() => { handleApproveAndRoute().catch(() => undefined); }}
              />
            </div>
          </div>
        </PivotItem>

        <PivotItem headerText="Path B: CAB Meeting & Executive Approvals" itemIcon="Calendar">
          <div style={{ paddingTop: 12, display: 'grid', gap: 10 }}>
            <div>
              <div style={{ fontWeight: 600, fontSize: 12.5, marginBottom: 6 }}>Select CAB &amp; Executive Stakeholders (Internal Audit omitted per policy)</div>
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 12 }}>
                {CAB_STAKEHOLDER_PRESETS.map(p => (
                  <Checkbox
                    key={p.key}
                    label={`${p.roleTitle}: ${p.name}`}
                    checked={selectedStakeholders.indexOf(p.key) >= 0}
                    onChange={(_, checked) => toggleStakeholder(p.key, checked)}
                  />
                ))}
              </div>
            </div>
            <RfcPeople label="Additional subsidiary CTO / MD / SME" service={service}
              multiple optional people={extraMembers} onChange={setExtraMembers} />
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(170px, 1fr))', gap: 10 }}>
              <TextField label="CAB Date" type="date" value={cabDate} onChange={(_, v) => setCabDate(v || '')} />
              <TextField label="Start Time (WAT)" type="time" value={cabStartTime} onChange={(_, v) => setCabStartTime(v || '14:00')} />
              <Dropdown
                label="Duration"
                selectedKey={cabDurationMins}
                options={[{ key: 30, text: '30 Minutes' }, { key: 60, text: '60 Minutes' }, { key: 90, text: '90 Minutes' }]}
                onChange={(_, opt) => opt && setCabDurationMins(Number(opt.key))}
              />
            </div>
            <TextField
              label="CAB Meeting Agenda / Deliberation Notes"
              placeholder="Summary points for the Change Advisory Board review"
              value={cabAgendaNotes}
              onChange={(_, v) => setCabAgendaNotes(v || '')}
            />
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10 }}>
              <PrimaryButton
                text={busy ? 'Scheduling...' : 'Auto-Schedule CAB Teams Meeting'}
                iconProps={{ iconName: 'TeamsLogo' }}
                disabled={busy}
                onClick={() => { handleScheduleCabMeeting().catch(() => undefined); }}
              />
              {details?.matrixManaged ? <span>Approvals follow the subsidiary matrix after completeness review. Meeting invitations are advisory.</span> : <DefaultButton
                text="Dispatch Executive Approval Cards"
                iconProps={{ iconName: 'Mail' }}
                disabled={busy}
                onClick={() => { handleDispatchExecutiveApprovals().catch(() => undefined); }}
              />}
            </div>
          </div>
        </PivotItem>
      </Pivot>
    </div>
  );
}
