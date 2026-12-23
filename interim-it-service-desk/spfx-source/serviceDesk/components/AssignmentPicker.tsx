import * as React from 'react';
import { DefaultButton, Dropdown, IButton, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import { AgentTicket, AssignmentAgent, TicketService, canReassignTicket } from '../domain/tickets';
import styles from './ServiceDesk.module.scss';

export default function AssignmentPicker({ service, ticket, disabled, onAssign }: {
  service: TicketService;
  ticket: AgentTicket;
  disabled: boolean;
  onAssign: (agentId: number) => void;
}): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [agents, setAgents] = React.useState<AssignmentAgent[]>();
  const [agentId, setAgentId] = React.useState<number>();
  const [error, setError] = React.useState(false);
  const [attempt, setAttempt] = React.useState(0);
  const openButton = React.useRef<IButton>(null);
  const panel = React.useRef<HTMLDivElement>(null);
  const returnFocus = React.useRef(false);
  const reassign = canReassignTicket(ticket);
  const label = reassign ? 'Reassign ticket' : 'Assign to agent';

  React.useEffect(() => { if (open) panel.current?.focus(); }, [open]);

  React.useEffect(() => {
    if (!open) {
      if (returnFocus.current) openButton.current?.focus();
      return;
    }
    let active = true;
    service.getAssignmentAgents(ticket).then(values => {
      if (active) setAgents(values);
    }).catch(() => {
      if (active) setError(true);
    });
    return () => { active = false; };
  }, [attempt, open, service, ticket]);

  if (!open) {
    return <DefaultButton componentRef={openButton} text={label} disabled={disabled}
      onClick={() => { returnFocus.current = true; setOpen(true); }} />;
  }
  return <div ref={panel} tabIndex={-1} role="group" aria-label={label} className={styles.assignmentPicker}>
    {error ? <MessageBar messageBarType={MessageBarType.error}>Could not load the team roster.</MessageBar> :
      !agents ? <Spinner label="Loading agents…" /> :
        !agents.length ? <p>No other eligible agents are in this team.</p> :
          <Dropdown label="Agent" placeholder="Choose a team member" selectedKey={agentId} disabled={disabled}
            options={agents.map(agent => ({ key: agent.id, text: agent.email ? `${agent.name} (${agent.email})` : agent.name }))}
            onChange={(_, option) => setAgentId(option ? Number(option.key) : undefined)} />}
    <div className={styles.assignmentActions}>
      {error ? <DefaultButton text="Retry loading agents" disabled={disabled}
        onClick={() => { setError(false); setAttempt(current => current + 1); }} /> :
        <PrimaryButton text={reassign ? 'Confirm reassignment' : 'Assign selected agent'} disabled={disabled || !agents?.some(agent => agent.id === agentId)}
          onClick={() => { if (agentId) onAssign(agentId); }} />}
      <DefaultButton text="Cancel" disabled={disabled}
        onClick={() => { setOpen(false); setAgents(undefined); setAgentId(undefined); setError(false); }} />
    </div>
  </div>;
}
