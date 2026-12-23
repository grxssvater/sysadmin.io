import * as React from 'react';
import { Icon } from '@fluentui/react';
import { findSubcategory } from '../domain/applicationSupport';
import { DbaHandoffState, ProductHandoffState, ProductReleaseDisposition } from '../domain/tickets';
import styles from './ServiceDesk.module.scss';

export interface ITicketLifecycleStepperProps {
  retrospective?: boolean;
  status: string;
  priority?: string;
  created: string;
  assignedToName?: string;
  managerEmail?: string;
  resolvedAt?: string;
  categoryCode?: string;
  appRequestType?: string;
  appFeature?: string;
  productHandoffState?: ProductHandoffState;
  dbaHandoffState?: DbaHandoffState;
  productReleaseDisposition?: ProductReleaseDisposition;
  slaPausedTotalSeconds?: number;
}

export function getSlaTarget(
  priority?: string,
  categoryCode?: string,
  appRequestType?: string,
  appFeature?: string
): { targetHours: number; label: string } {
  if (categoryCode === 'APPSUPPORT') {
    const sub = findSubcategory(appRequestType, appFeature);
    if (sub) {
      switch (sub.targetHours) {
        case 4: return { targetHours: 4, label: '4-Hour Target Window (Fast-track)' };
        case 24: return { targetHours: 24, label: '24-Hour Target Window (Standard)' };
        case 48: return { targetHours: 48, label: '48-Hour Target Window (Extended)' };
      }
    }
  }
  switch (priority) {
    case 'P1': return { targetHours: 4, label: '4-Hour Target Window (P1 Critical)' };
    case 'P2': return { targetHours: 8, label: '8-Hour Target Window (P2 High)' };
    case 'P3': return { targetHours: 24, label: '24-Hour Target Window (P3 Standard)' };
    case 'P4': return { targetHours: 48, label: '48-Hour Target Window (P4 Low)' };
    default: return { targetHours: 24, label: '24-Hour Target Window' };
  }
}

export function formatElapsedTime(createdIso: string): string {
  const diffMs = Math.max(0, Date.now() - new Date(createdIso).getTime());
  const mins = Math.floor(diffMs / 60000);
  if (mins < 1) return 'Just now';
  if (mins < 60) return `${mins}m ago`;
  const hours = Math.floor(mins / 60);
  if (hours < 24) return `${hours}h ${mins % 60}m ago`;
  const days = Math.floor(hours / 24);
  return `${days}d ${hours % 24}h ago`;
}

type StepState = 'completed' | 'active' | 'upcoming';

interface StepDef {
  number: number;
  label: string;
  description: string;
  iconName: string;
  state: StepState;
}

export function computeLifecycleSteps(
  status: string,
  created: string,
  assignedToName?: string,
  managerEmail?: string,
  categoryCode?: string,
  retrospective = false
): StepDef[] {
  const createdDate = new Date(created);
  const formattedCreated = isNaN(createdDate.getTime())
    ? 'Recorded'
    : createdDate.toLocaleTimeString('en-NG', { hour: '2-digit', minute: '2-digit', timeZone: 'Africa/Lagos' });

  let step2State: StepState = 'upcoming';
  let step2Label = 'Triage / Approval';
  let step2Desc = 'Pending triage';

  let step3State: StepState = 'upcoming';
  let step3Desc = 'Awaiting engineer dispatch';

  let step4State: StepState = 'upcoming';
  let step4Desc = 'Awaiting resolution';

  if (status === 'New') {
    step2State = 'active';
    step2Label = 'Triage Queue';
    step2Desc = categoryCode === 'APPSUPPORT' ? 'In queue (10m assignment target)' : 'In queue for support lead assignment';
  } else if (status === 'Pending Approval') {
    step2State = 'active';
    step2Label = 'Awaiting Approval';
    const isCloud = ['CLOUDPROVISIONING', 'CLOUDINFRA', 'DBA', 'DEVOPS', 'DEVSECOPS'].indexOf(categoryCode || '') >= 0;
    const isChange = categoryCode === 'CHANGEREQUEST';
    const isDataHandling = categoryCode === 'DATAHANDLING';
    const roleLabel = isCloud ? 'Cloud Approver' : isChange ? 'Change Governance' : isDataHandling ? 'System Owner / Data Owner / CISO / GCIO' : 'Line Manager';
    step2Desc = managerEmail ? `Sent to ${roleLabel} (${managerEmail})` : `Awaiting ${roleLabel} sign-off`;
  } else if (status === 'Assigned') {
    step2State = 'completed';
    step2Label = 'Assigned';
    step2Desc = assignedToName ? `Assigned to ${assignedToName}` : 'Assigned to Support Team';
    step3State = 'active';
    step3Desc = 'Assigned & ready for resolution';
  } else if (status === 'In Progress') {
    step2State = 'completed';
    step2Label = 'Assigned';
    step2Desc = assignedToName ? `Assigned to ${assignedToName}` : 'Assigned';
    step3State = 'active';
    step3Desc = 'Engineer actively handling request';
  } else if (status === 'Resolved' || status === 'Closed') {
    step2State = 'completed';
    step2Label = 'Triage & Approval';
    step2Desc = 'Completed';
    step3State = 'completed';
    step3Desc = retrospective ? 'Intervention already performed' : 'Fulfilled by engineering';
    step4State = 'completed';
    step4Desc = status === 'Closed' ? 'Closed' : 'Resolution delivered';
  }

  return [
    {
      number: 1,
      label: 'Submitted',
      description: formattedCreated,
      iconName: 'Send',
      state: 'completed'
    },
    {
      number: 2,
      label: step2Label,
      description: step2Desc,
      iconName: status === 'Pending Approval' ? 'Contact' : 'CheckList',
      state: step2State
    },
    {
      number: 3,
      label: retrospective ? 'Emergency action' : 'In Progress',
      description: step3Desc,
      iconName: 'Processing',
      state: step3State
    },
    {
      number: 4,
      label: status === 'Closed' ? 'Closed' : 'Resolution',
      description: step4Desc,
      iconName: 'Completed',
      state: step4State
    }
  ];
}

export default function TicketLifecycleStepper({
  status,
  priority,
  created,
  assignedToName,
  managerEmail,
  categoryCode,
  appRequestType,
  appFeature,
  productHandoffState,
  dbaHandoffState,
  productReleaseDisposition,
  slaPausedTotalSeconds,
  retrospective
}: ITicketLifecycleStepperProps): React.ReactElement {
  const steps = computeLifecycleSteps(status, created, assignedToName, managerEmail, categoryCode, retrospective);
  const sla = getSlaTarget(priority, categoryCode, appRequestType, appFeature);
  const elapsed = formatElapsedTime(created);

  const isResolvedOrClosed = status === 'Resolved' || status === 'Closed';
  const isPausedEng = !isResolvedOrClosed && productHandoffState === 'WithProduct';
  const isPausedDba = !isResolvedOrClosed && dbaHandoffState === 'WithDba';
  const pausedMins = slaPausedTotalSeconds && slaPausedTotalSeconds > 0 ? Math.round(slaPausedTotalSeconds / 60) : 0;

  return (
    <div className={styles.stepperContainer} role="region" aria-label="Ticket progress and lifecycle status">
      {/* Top SLA and Velocity Banner */}
      <div className={styles.stepperMetaRow}>
        <div className={styles.stepperSlaPill}>
          <Icon iconName="Clock" className={styles.stepperSlaIcon} />
          <span>SLA Target: <strong>{sla.label}</strong></span>
        </div>
        <div className={styles.stepperElapsedBadge} style={{ display: 'flex', flexWrap: 'wrap', gap: 6, alignItems: 'center' }}>
          <span>Submitted <strong>{elapsed}</strong></span>
          {isPausedEng && (
            <span style={{ padding: '2px 7px', borderRadius: 999, fontSize: 11, fontWeight: 700, backgroundColor: '#fef3c7', color: '#92400e', border: '1px solid #f59e0b' }}>
              SLA Paused (Engineering)
            </span>
          )}
          {isPausedDba && (
            <span style={{ padding: '2px 7px', borderRadius: 999, fontSize: 11, fontWeight: 700, backgroundColor: '#fef3c7', color: '#92400e', border: '1px solid #f59e0b' }}>
              SLA Paused (DBA)
            </span>
          )}
          {!isPausedEng && !isPausedDba && pausedMins > 0 && (
            <span style={{ padding: '2px 7px', borderRadius: 999, fontSize: 11, fontWeight: 600, backgroundColor: '#f3f4f6', color: '#374151', border: '1px solid #d1d5db' }}>
              Paused {pausedMins >= 60 ? `${Math.floor(pausedMins / 60)}h ${pausedMins % 60}m` : `${pausedMins}m`}
            </span>
          )}
          {productReleaseDisposition && (
            <span
              style={{
                padding: '2px 7px',
                borderRadius: 999,
                fontSize: 11,
                fontWeight: 700,
                backgroundColor: productReleaseDisposition === 'Hotfix' ? '#fee2e2' : '#e0f2fe',
                color: productReleaseDisposition === 'Hotfix' ? '#991b1b' : '#075985',
                border: `1px solid ${productReleaseDisposition === 'Hotfix' ? '#ef4444' : '#0284c7'}`
              }}
            >
              {productReleaseDisposition === 'Hotfix' ? 'Disposition: Hotfix' : 'Disposition: Scheduled Release'}
            </span>
          )}
          {isResolvedOrClosed && <span className={styles.stepperResolvedTag}>✓ Completed</span>}
        </div>
      </div>

      {/* Progress Track & Steps */}
      <div className={styles.stepperTrack}>
        {steps.map((step, idx) => {
          const isLast = idx === steps.length - 1;
          const stepClass =
            step.state === 'completed'
              ? styles.stepCompleted
              : step.state === 'active'
              ? styles.stepActive
              : styles.stepUpcoming;

          return (
            <React.Fragment key={step.number}>
              <div className={`${styles.stepNode} ${stepClass}`}>
                <div className={styles.stepBubble} aria-label={`Step ${step.number}: ${step.label} (${step.state})`}>
                  {step.state === 'completed' ? (
                    <Icon iconName="CheckMark" />
                  ) : (
                    <span>{step.number}</span>
                  )}
                </div>
                <div className={styles.stepTextWrap}>
                  <strong className={styles.stepTitle}>{step.label}</strong>
                  <span className={styles.stepDesc}>{step.description}</span>
                </div>
              </div>

              {!isLast && (
                <div
                  className={`${styles.stepConnector} ${step.state === 'completed' ? styles.stepConnectorActive : ''}`}
                  aria-hidden="true"
                />
              )}
            </React.Fragment>
          );
        })}
      </div>
    </div>
  );
}
