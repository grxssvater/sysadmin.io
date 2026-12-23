import useActionReceipt from '../../serviceDesk/components/useActionReceipt';
import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Dropdown,
  Icon,
  IDropdownOption,
  MessageBar,
  MessageBarType,
  Panel,
  PanelType,
  Pivot,
  PivotItem,
  PrimaryButton,
  SearchBox,
  Shimmer,
  Spinner,
  SpinnerSize
} from '@fluentui/react';
import { Guid } from '@microsoft/sp-core-library';
import {
  affectedAudienceLabel,
  AgentTicket,
  AssignmentReceipt,
  TicketService,
  canReassignTicket,
  isUnassignedTicket,
  isEscalatedUnassigned
} from '../../serviceDesk/domain/tickets';
import { exportTicketsToCsv, downloadCsv } from '../../serviceDesk/domain/export';
import { MetricFilterType } from './OperationsMetricsCards';
import AgentStatsPanel from './AgentStatsPanel';
import AssignmentPicker from '../../serviceDesk/components/AssignmentPicker';
import TicketAttachments from '../../serviceDesk/components/TicketAttachments';
import ApplicationSupportSummary from '../../serviceDesk/components/ApplicationSupportSummary';
import ChangeRequestSummary from '../../serviceDesk/components/ChangeRequestSummary';
import ChangeTriageDispatchPanel from './ChangeTriageDispatchPanel';
import { findSubcategory } from '../../serviceDesk/domain/applicationSupport';
import HROnboardingSummary from '../../serviceDesk/components/HROnboardingSummary';
import CloudProvisioningSummary from '../../serviceDesk/components/CloudProvisioningSummary';
import {
  parseCloudProvisioningFromDescription,
  cloudProviders,
  cloudEnvironments,
  infrastructureDisciplines
} from '../../serviceDesk/domain/cloudProvisioning';
import ProductHandoff from './ProductHandoff';
import DbaHandoff from './DbaHandoff';
import ImpactAssessment from '../../serviceDesk/components/ImpactAssessment';
import Resolution from '../../serviceDesk/components/Resolution';
import HardwareSummary from '../../serviceDesk/components/HardwareSummary';
import DataHandlingSummary from '../../serviceDesk/components/DataHandlingSummary';
import ApprovalHistoryPanel from './ApprovalHistoryPanel';

function buildTeamsChatUrl(ticket: AgentTicket): string | undefined {
  const email = (ticket.requesterEmail || '').trim();
  if (!email || !email.includes('@')) return undefined;
  const name = (ticket.requesterName || '').trim() || email;
  const link = `${window.location.origin}/sites/ITServiceDesk/SitePages/Operations.aspx?view=queue&ticket=${ticket.id}`;
  const msg = [
    `Hi ${name}, can we talk about this ticket?`,
    '',
    `Ticket: ${ticket.ticketNumber}`,
    `Subject: ${ticket.subject}`,
    `Status: ${ticket.status}`,
    `Link: ${link}`
  ].join('\n');
  return `https://tenant.example.invalid/l/chat/0/0?users=${encodeURIComponent(email)}&message=${encodeURIComponent(msg)}`;
}
import { parseDataHandlingFromDescription } from '../../serviceDesk/domain/dataHandling';
import SoftwareSummary from '../../serviceDesk/components/SoftwareSummary';
import M365Summary from '../../serviceDesk/components/M365Summary';
import AccessSummary from '../../serviceDesk/components/AccessSummary';
import UserAdminSummary from '../../serviceDesk/components/UserAdminSummary';
import NetworkSummary from '../../serviceDesk/components/NetworkSummary';
import MessageThread from '../../serviceDesk/components/MessageThread';
import CommandPalette from './CommandPalette';
import styles from './ServiceDeskOperations.module.scss';
import deskStyles from '../../serviceDesk/components/ServiceDesk.module.scss';

export interface IQueueWorkbenchProps {
  service: TicketService;
  ticketId?: number;
  currentUserEmail?: string;
  currentUserName?: string;
  metricFilter?: MetricFilterType;
  onClearMetricFilter?: () => void;
}

type WorkloadFilter = 'all' | 'unassigned' | 'mine' | 'escalated';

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

export function getTeamName(teamId: number): string {
  switch (teamId) {
    case 13: return 'IT Support';
    case 21: return 'Product/Application Support';
    case 36: return 'Cloud Infrastructure';
    case 37: return 'Database Administration';
    case 38: return 'DevOps & Platform';
    case 48: return 'Governance & Administration';
    case 58: return 'DevSecOps & Information Security';
    case 61: return 'Product Engineering';
    default: return `Team ${teamId}`;
  }
}

export interface ISlaCountdown {
  remainingMinutes: number;
  label: string;
  isBreached: boolean;
  isUrgent: boolean;
  isPaused?: boolean;
  pauseReason?: string;
  percentRemaining: number;
  targetHours: number;
}

export interface ISlaPauseOptions {
  slaPausedAt?: string;
  slaPausedTotalSeconds?: number;
  productHandoffState?: string;
  dbaHandoffState?: string;
}

export function computeSlaCountdown(
  createdIso: string,
  priority?: string,
  resolvedAt?: string,
  now = Date.now(),
  categoryCode?: string,
  appRequestType?: string,
  appFeature?: string,
  pauseOptions?: ISlaPauseOptions
): ISlaCountdown {
  let targetHours = 24;
  if (categoryCode === 'APPSUPPORT') {
    const sub = findSubcategory(appRequestType, appFeature);
    if (sub) {
      targetHours = sub.targetHours;
    } else {
      switch (priority) {
        case 'P1': targetHours = 4; break;
        case 'P2': targetHours = 8; break;
        case 'P3': targetHours = 24; break;
        case 'P4': targetHours = 48; break;
        default: targetHours = 24; break;
      }
    }
  } else {
    switch (priority) {
      case 'P1': targetHours = 4; break;
      case 'P2': targetHours = 8; break;
      case 'P3': targetHours = 24; break;
      case 'P4': targetHours = 48; break;
      default: targetHours = 24; break;
    }
  }
  const targetMs = targetHours * 60 * 60 * 1000;
  const createdMs = new Date(createdIso).getTime();
  const effectiveEndMs = resolvedAt ? new Date(resolvedAt).getTime() : now;

  const isActivelyPaused = !resolvedAt && Boolean(
    pauseOptions && (
      pauseOptions.productHandoffState === 'WithProduct' ||
      pauseOptions.dbaHandoffState === 'WithDba' ||
      !!pauseOptions.slaPausedAt
    )
  );
  const pausedAtMs = pauseOptions?.slaPausedAt ? new Date(pauseOptions.slaPausedAt).getTime() : NaN;
  const activePauseMs = isActivelyPaused && Number.isFinite(pausedAtMs)
    ? Math.max(0, effectiveEndMs - pausedAtMs)
    : 0;
  const totalPausedMs = Math.max(0, (pauseOptions?.slaPausedTotalSeconds || 0) * 1000) + activePauseMs;
  const elapsedMs = Math.max(0, effectiveEndMs - createdMs - totalPausedMs);
  const remainingMs = targetMs - elapsedMs;
  const remainingMinutes = Math.round(remainingMs / 60000);
  const percentRemaining = Math.max(0, Math.min(100, Math.round((remainingMs / targetMs) * 100)));
  const isBreached = remainingMinutes <= 0;
  const isUrgent = !isActivelyPaused && !isBreached && percentRemaining <= 25;

  const pauseReason = isActivelyPaused
    ? (pauseOptions?.dbaHandoffState === 'WithDba' ? 'DBA' : 'Engineering')
    : undefined;

  let label = '';
  if (resolvedAt) {
    label = isBreached ? 'Resolved (SLA Breached)' : 'Resolved within SLA';
  } else if (isActivelyPaused) {
    const remAbs = Math.max(0, remainingMinutes);
    const remStr = remAbs < 60 ? `${remAbs}m` : `${Math.floor(remAbs / 60)}h ${remAbs % 60}m`;
    label = `SLA Paused (${pauseReason}) - ${remStr} left`;
  } else if (isBreached) {
    const overdueMins = Math.abs(remainingMinutes);
    if (overdueMins < 60) label = `Breached by ${overdueMins}m`;
    else label = `Breached by ${Math.floor(overdueMins / 60)}h ${overdueMins % 60}m`;
  } else {
    if (remainingMinutes < 60) label = `Due in ${remainingMinutes}m`;
    else label = `Due in ${Math.floor(remainingMinutes / 60)}h ${remainingMinutes % 60}m`;
  }

  return {
    remainingMinutes,
    label,
    isBreached,
    isUrgent,
    isPaused: isActivelyPaused,
    pauseReason,
    percentRemaining,
    targetHours
  };
}

export default function QueueWorkbench({
  service,
  ticketId,
  currentUserEmail,
  currentUserName,
  metricFilter,
  onClearMetricFilter
}: IQueueWorkbenchProps): React.ReactElement {
  const workbenchRef = React.useRef<HTMLDivElement>(null);
  const [isAdmin, setIsAdmin] = React.useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = React.useState(() => typeof window !== 'undefined' && window.innerWidth <= 900);
  const filterBodyId = React.useId();
  const [compactDensity, setCompactDensity] = React.useState(false);
  const [showAgentStats, setShowAgentStats] = React.useState(false);
  const [isWideViewport, setIsWideViewport] = React.useState(() => typeof window !== 'undefined' && window.innerWidth >= 1360);
  React.useEffect(() => {
    service.isAdminUser?.().then(setIsAdmin).catch(() => setIsAdmin(false));
  }, [service]);
  React.useEffect(() => {
    const onResize = (): void => setIsWideViewport(window.innerWidth >= 1360);
    window.addEventListener('resize', onResize);
    return () => window.removeEventListener('resize', onResize);
  }, []);
  React.useEffect(() => {
    const element = workbenchRef.current;
    if (!element) return;
    const update = (): void => {
      const bounds = element.getBoundingClientRect();
      const top = Math.max(64, Math.min(bounds.top, window.innerHeight - 300));
      element.style.setProperty('--inspector-top', `${top}px`);
      element.style.setProperty('--inspector-right', `${Math.max(0, window.innerWidth - bounds.right)}px`);
      element.style.setProperty('--workbench-height', `${Math.max(280, window.innerHeight - top - 16)}px`);
    };
    const observer = new ResizeObserver(update);
    if (element.parentElement) observer.observe(element.parentElement);
    window.addEventListener('resize', update);
    window.addEventListener('scroll', update, true);
    update();
    return () => {
      observer.disconnect();
      window.removeEventListener('resize', update);
      window.removeEventListener('scroll', update, true);
    };
  }, []);
  const [items, setItems] = React.useState<AgentTicket[]>([]);
  const [busy, setBusy] = React.useState(true);
  const [saving, setSaving] = React.useState(false);
  const [savingBulk, setSavingBulk] = React.useState(false);
  const [bulkFeedback, setBulkFeedback] = React.useState('');
  const [error, setError] = React.useState('');
  const [query, setQuery] = React.useState('');
  const [selectedTeamId, setSelectedTeamId] = React.useState<number | 'all'>('all');
  const [workloadFilter, setWorkloadFilter] = React.useState<WorkloadFilter>('all');
  const [statusFilter, setStatusFilter] = React.useState<string>('');
  const [priorityFilter, setPriorityFilter] = React.useState<string>('');
  const [providerFilter, setProviderFilter] = React.useState<string>('all');
  const [envFilter, setEnvFilter] = React.useState<string>('all');
  const [disciplineFilter, setDisciplineFilter] = React.useState<string>('all');
  const [newestFirst, setNewestFirst] = React.useState(true);
  const [selectedId, setSelectedId] = React.useState<number | undefined>(ticketId);
  const inspectorRef = React.useRef<HTMLElement>(null);
  const inspectorReturnFocus = React.useRef<HTMLElement | undefined>(undefined);
  const closeInspector = React.useCallback((): void => {
    setSelectedId(undefined);
    window.requestAnimationFrame(() => inspectorReturnFocus.current?.focus({ preventScroll: true }));
  }, []);
  React.useEffect(() => {
    if (selectedId && isWideViewport) {
      if (document.activeElement instanceof HTMLElement && !inspectorRef.current?.contains(document.activeElement)) {
        inspectorReturnFocus.current = document.activeElement;
      }
      inspectorRef.current?.focus({ preventScroll: true });
    }
  }, [selectedId, isWideViewport]);
  const [activeDrawerTab, setActiveDrawerTab] = React.useState<string>('overview');
  React.useEffect(() => { setActiveDrawerTab('overview'); }, [selectedId]);
  const [selectedTicketIds, setSelectedTicketIds] = React.useState<Set<number>>(new Set());
  const [isCommandPaletteOpen, setIsCommandPaletteOpen] = React.useState(false);
  const [queueDirectory, setQueueDirectory] = React.useState<{ id: number; title: string; code: string }[]>([]);
  const [command, setCommand] = React.useState<{ ticket: AgentTicket; operationId: string; agentId?: number; receipt?: AssignmentReceipt }>();

  React.useEffect(() => {
    service.getQueueDirectories?.().then(setQueueDirectory).catch(() => undefined);
  }, [service]);

  React.useEffect(() => {
    const handleGlobalKeyDown = (e: KeyboardEvent): void => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setIsCommandPaletteOpen(prev => !prev);
      }
    };
    window.addEventListener('keydown', handleGlobalKeyDown);
    return () => window.removeEventListener('keydown', handleGlobalKeyDown);
  }, []);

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
    setBusy(true);
    setError('');
    try {
      let latest = await service.getTeamRequests(undefined, newestFirst);
      if (ticketId && !latest.some(t => t.id === ticketId)) {
        const specific = await service.getTeamRequests(ticketId, newestFirst);
        latest = [...latest, ...specific];
      }
      setItems(latest);
      if (operationId) {
        const receipt = await service.getAssignment(operationId);
        if (receipt) setCommand(cur => cur?.operationId === operationId ? { ...cur, receipt } : cur);
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not load queue requests.');
    } finally {
      setBusy(false);
    }
  }, [service, operationId, ticketId, newestFirst]);

  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  React.useEffect(() => {
    if (ticketId !== undefined) {
      setSelectedId(ticketId);
      setActiveDrawerTab('overview');
    }
  }, [ticketId]);

  // Synchronize metric card clicks into queue filters
  React.useEffect(() => {
    if (!metricFilter || metricFilter === 'none') return;
    setSelectedTeamId('all');
    if (metricFilter === 'backlog') {
      setWorkloadFilter('all');
      setStatusFilter('');
      setPriorityFilter('');
    } else if (metricFilter === 'unassigned') {
      setWorkloadFilter('unassigned');
      setStatusFilter('');
      setPriorityFilter('');
    } else if (metricFilter === 'highPriority') {
      setPriorityFilter('P1_P2');
      setWorkloadFilter('all');
      setStatusFilter('');
    } else if (metricFilter === 'resolved') {
      setStatusFilter('Resolved_Closed');
      setWorkloadFilter('all');
      setPriorityFilter('');
    } else if (metricFilter === 'slaRisk') {
      setWorkloadFilter('escalated');
      setStatusFilter('');
      setPriorityFilter('');
    }
  }, [metricFilter]);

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
    setCommand(next);
    setSaving(true);
    setError('');

    // Freshservice-style instant optimistic assignment in UI (0ms perceived latency)
    if (next.agentId === undefined) {
      setItems(curr => curr.map(it => it.id === selected.id ? {
        ...it,
        isAssignedToMe: true,
        assignedToName: currentUserEmail ? currentUserEmail.split('@')[0] : 'You',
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
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not save assignment.');
    } finally {
      setSaving(false);
    }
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

  // Discover distinct teams from configured queues and loaded items
  const distinctTeams = React.useMemo(() => {
    const map = new Map<number, string>();
    for (const q of queueDirectory) {
      map.set(q.id, q.code === 'IT' ? 'IT Support' : q.title.replace(/^SD\s+/, ''));
    }
    for (const item of items) {
      if (item.teamId && !map.has(item.teamId)) {
        map.set(item.teamId, getTeamName(item.teamId));
      }
    }
    return Array.from(map.entries()).map(([id, title]) => ({ id, title }));
  }, [items, queueDirectory]);

  // SLA breach risk calculation
  const now = Date.now();
  const slaRiskCount = React.useMemo(() => {
    return items.filter(item => {
      const isOpen = item.status === 'New' || item.status === 'Assigned' || item.status === 'In Progress';
      if (!isOpen) return false;
      const ageHours = (now - new Date(item.created).getTime()) / (1000 * 60 * 60);
      return (item.priority === 'P1' && ageHours > 2) || (item.priority === 'P2' && ageHours > 4);
    }).length;
  }, [items, now]);

  const scopedItems = React.useMemo(() => {
    if (selectedTeamId === 'all') return items;
    return items.filter(i => i.teamId === selectedTeamId || i.escalatedTeamId === selectedTeamId);
  }, [items, selectedTeamId]);

  const escalatedCount = React.useMemo(() => {
    return scopedItems.filter(item => isEscalatedUnassigned(item, now)).length;
  }, [scopedItems, now]);

  // Dynamic Filtering
  const filtered = React.useMemo(() => {
    return items.filter(i => {
      if (selectedTeamId !== 'all' && i.teamId !== selectedTeamId && i.escalatedTeamId !== selectedTeamId) return false;
      if (workloadFilter === 'unassigned' && (i.assignedToId || i.status === 'Closed' || i.status === 'Resolved' || i.status === 'Rejected' || i.status === 'Cancelled')) return false;
      if (workloadFilter === 'mine' && !i.isAssignedToMe) return false;
      if (workloadFilter === 'escalated' && !isEscalatedUnassigned(i, now)) return false;
      if (statusFilter) {
        if (statusFilter === 'Resolved_Closed') {
          if (i.status !== 'Resolved' && i.status !== 'Closed') return false;
        } else if (i.status !== statusFilter) {
          return false;
        }
      }
      if (priorityFilter) {
        if (priorityFilter === 'P1_P2') {
          if (i.priority !== 'P1' && i.priority !== 'P2') return false;
        } else if (i.priority !== priorityFilter) {
          return false;
        }
      }
      if (providerFilter !== 'all' || envFilter !== 'all' || disciplineFilter !== 'all') {
        const cloud = parseCloudProvisioningFromDescription(i.description);
        if (!cloud) return false;
        if (providerFilter !== 'all' && cloud.cloudProvider !== providerFilter) return false;
        if (envFilter !== 'all' && cloud.cloudEnvironment !== envFilter) return false;
        if (disciplineFilter !== 'all' && (cloud.discipline || '') !== disciplineFilter) return false;
      }
      if (query.trim()) {
        const q = query.toLowerCase().trim();
        const numMatch = (i.ticketNumber || '').toLowerCase().includes(q);
        const subjMatch = (i.subject || '').toLowerCase().includes(q);
        const descMatch = (i.description || '').toLowerCase().includes(q);
        const agentMatch = (i.assignedToName || '').toLowerCase().includes(q);
        if (!numMatch && !subjMatch && !descMatch && !agentMatch) return false;
      }
      return true;
    }).sort((a, b) =>
      (new Date(a.created).getTime() - new Date(b.created).getTime() || a.id - b.id) * (newestFirst ? -1 : 1)
    );
  }, [items, selectedTeamId, workloadFilter, statusFilter, priorityFilter, providerFilter, envFilter, disciplineFilter, query, newestFirst, now]);

  // Bulk actions handling
  const handleBulkAssignToMe = async (): Promise<void> => {
    const eligible = items.filter(
      i => selectedTicketIds.has(i.id) && isUnassignedTicket(i) && !i.isOwnRequest
    );
    if (!eligible.length) {
      setBulkFeedback('None of the selected tickets are unassigned eligible requests.');
      return;
    }

    setSavingBulk(true);
    setBulkFeedback('');
    setError('');

    // Freshservice-style instant optimistic bulk assignment in UI (0ms perceived latency)
    const eligibleIds = new Set(eligible.map(e => e.id));
    setItems(curr => curr.map(it => eligibleIds.has(it.id) ? {
      ...it,
      isAssignedToMe: true,
      assignedToName: currentUserEmail ? currentUserEmail.split('@')[0] : 'You',
      status: it.status === 'New' ? 'In Progress' : it.status
    } : it));

    let successCount = 0;
    const errors: string[] = [];

    await Promise.all(
      eligible.map(async ticket => {
        try {
          const opId = Guid.newGuid().toString();
          await service.assignToSelf(ticket, opId);
          successCount++;
        } catch (e) {
          errors.push(e instanceof Error ? e.message : `Failed to assign ${ticket.ticketNumber}`);
        }
      })
    );

    setSavingBulk(false);
    setSelectedTicketIds(new Set());
    await load();

    if (successCount > 0) {
      setBulkFeedback(`Successfully assigned ${successCount} ticket(s) to you.`);
    }
    if (errors.length > 0) {
      setError(`${errors.length} ticket(s) could not be assigned: ${errors[0]}`);
    }
  };

  const handleExportSelectedCsv = (): void => {
    const selectedItems = items.filter(i => selectedTicketIds.has(i.id));
    if (!selectedItems.length) return;
    const csv = exportTicketsToCsv(selectedItems);
    const dateStr = new Date().toISOString().slice(0, 10);
    downloadCsv(`operations-selected-tickets-${dateStr}.csv`, csv);
  };

  const finished = !!command?.receipt && command.receipt.state !== 'Pending';

  const getPriorityStripeClass = (priority?: string): string => {
    switch (priority) {
      case 'P1': return styles.priorityStripe_P1;
      case 'P2': return styles.priorityStripe_P2;
      case 'P3': return styles.priorityStripe_P3;
      case 'P4': return styles.priorityStripe_P4;
      default: return '';
    }
  };

  return (
    <div ref={workbenchRef} className={`${styles.workbenchSplit} ${selected && isWideViewport ? styles.workbenchWithInspector : ''}`}>
      {/* ZONE 1: Left Collapsible Filter Sidebar */}
      <aside className={sidebarCollapsed ? styles.filterSidebarCollapsed : styles.filterSidebar} aria-label="Ticket Filters">
        <div className={styles.filterSidebarHeader}>
          <span className={styles.filterSidebarTitle}>Filter Tickets</span>
          <button
            type="button"
            className={styles.inspectorSplitClose}
            onClick={() => setSidebarCollapsed(v => !v)}
            title={sidebarCollapsed ? 'Show ticket filters' : 'Hide ticket filters'}
            aria-label={sidebarCollapsed ? 'Show ticket filters' : 'Hide ticket filters'}
            aria-expanded={!sidebarCollapsed}
            aria-controls={sidebarCollapsed ? undefined : filterBodyId}
          >
            <Icon iconName="Filter" />
          </button>
        </div>

        {!sidebarCollapsed && (
          <div id={filterBodyId} className={styles.filterSidebarBody}>
            <div>
              <div className={styles.filterSectionTitle}>View Scope</div>
              <div className={styles.filterFacetList} role="group" aria-label="Workload Focus">
                <button
                  type="button"
                  className={`${styles.filterFacetBtn} ${workloadFilter === 'all' ? styles.filterFacetBtnActive : ''}`}
                  onClick={() => setWorkloadFilter('all')}
                >
                  <span>All Requests</span>
                  <span className={styles.filterFacetCount}>{scopedItems.length}</span>
                </button>
                <button
                  type="button"
                  className={`${styles.filterFacetBtn} ${workloadFilter === 'unassigned' ? styles.filterFacetBtnActive : ''}`}
                  onClick={() => setWorkloadFilter(cur => cur === 'unassigned' ? 'all' : 'unassigned')}
                >
                  <span>Unassigned</span>
                  <span className={styles.filterFacetCount}>{scopedItems.filter(i => !i.assignedToId && i.status !== 'Closed' && i.status !== 'Resolved' && i.status !== 'Rejected' && i.status !== 'Cancelled').length}</span>
                </button>
                <button
                  type="button"
                  className={`${styles.filterFacetBtn} ${workloadFilter === 'mine' ? styles.filterFacetBtnActive : ''}`}
                  onClick={() => setWorkloadFilter(cur => cur === 'mine' ? 'all' : 'mine')}
                >
                  <span>Assigned to Me</span>
                  <span className={styles.filterFacetCount}>{scopedItems.filter(i => i.isAssignedToMe).length}</span>
                </button>
                {showAgentStats && (
        <AgentStatsPanel
          items={scopedItems}
          now={now}
          scopeLabel={selectedTeamId === 'all' ? 'All Queues' : (distinctTeams.find(t => t.id === selectedTeamId)?.title || `Team ${selectedTeamId}`)}
        />
      )}

      {escalatedCount > 0 && (
                  <button
                    type="button"
                    className={`${styles.filterFacetBtn} ${workloadFilter === 'escalated' ? styles.filterFacetBtnActive : ''}`}
                    style={workloadFilter !== 'escalated' ? { color: '#a80000' } : undefined}
                    onClick={() => setWorkloadFilter(cur => cur === 'escalated' ? 'all' : 'escalated')}
                  >
                    <span>Escalated</span>
                    <span className={styles.filterFacetCount}>{escalatedCount}</span>
                  </button>
                )}
              </div>
            </div>

            <div>
              <div className={styles.filterSectionTitle}>Support Queue</div>
              <div className={styles.filterFacetList} role="tablist" aria-label="Support Team Queues">
                <button
                  type="button"
                  role="tab"
                  aria-selected={selectedTeamId === 'all'}
                  className={`${styles.filterFacetBtn} ${selectedTeamId === 'all' ? styles.filterFacetBtnActive : ''}`}
                  onClick={() => setSelectedTeamId('all')}
                >
                  <span>All Queues</span>
                  <span className={styles.filterFacetCount}>{items.length}</span>
                </button>
                {distinctTeams.map(team => {
                  const teamCount = items.filter(i => i.teamId === team.id || i.escalatedTeamId === team.id).length;
                  const isActive = selectedTeamId === team.id;
                  return (
                    <button
                      key={team.id}
                      type="button"
                      role="tab"
                      aria-selected={isActive}
                      className={`${styles.filterFacetBtn} ${isActive ? styles.filterFacetBtnActive : ''}`}
                      onClick={() => setSelectedTeamId(team.id)}
                    >
                      <span>{team.title}</span>
                      <span className={styles.filterFacetCount}>{teamCount}</span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div>
              <div className={styles.filterSectionTitle}>Status</div>
              <Dropdown
                ariaLabel="Filter by Status"
                placeholder="All Statuses"
                selectedKey={statusFilter}
                options={[
                  { key: '', text: 'All Statuses' },
                  { key: 'New', text: 'New' },
                  { key: 'Assigned', text: 'Assigned' },
                  { key: 'In Progress', text: 'In Progress' },
                  { key: 'Pending Approval', text: 'Pending Approval' },
                  { key: 'Resolved', text: 'Resolved' },
                  { key: 'Closed', text: 'Closed' },
                  { key: 'Resolved_Closed', text: 'Resolved & Closed' }
                ]}
                onChange={(_, opt?: IDropdownOption) => setStatusFilter(String(opt?.key || ''))}
              />
            </div>

            <div>
              <div className={styles.filterSectionTitle}>Priority</div>
              <Dropdown
                ariaLabel="Filter by Priority"
                placeholder="All Priorities"
                selectedKey={priorityFilter}
                options={[
                  { key: '', text: 'All Priorities' },
                  { key: 'P1_P2', text: 'P1 & P2 High Priority' },
                  { key: 'P1', text: 'P1 - Critical' },
                  { key: 'P2', text: 'P2 - High' },
                  { key: 'P3', text: 'P3 - Standard' },
                  { key: 'P4', text: 'P4 - Low' }
                ]}
                onChange={(_, opt?: IDropdownOption) => setPriorityFilter(String(opt?.key || ''))}
              />
            </div>

            <div>
              <div className={styles.filterSectionTitle}>Cloud &amp; Infrastructure</div>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                <Dropdown
                  ariaLabel="Filter by Cloud Provider"
                  placeholder="All Providers"
                  selectedKey={providerFilter}
                  options={[
                    { key: 'all', text: 'All Providers' },
                    ...cloudProviders.map(p => ({ key: p.key, text: p.text }))
                  ]}
                  onChange={(_, opt?: IDropdownOption) => setProviderFilter(String(opt?.key || 'all'))}
                />
                <Dropdown
                  ariaLabel="Filter by Environment"
                  placeholder="All Environments"
                  selectedKey={envFilter}
                  options={[
                    { key: 'all', text: 'All Environments' },
                    ...cloudEnvironments.map(e => ({ key: e.key, text: e.text }))
                  ]}
                  onChange={(_, opt?: IDropdownOption) => setEnvFilter(String(opt?.key || 'all'))}
                />
                <Dropdown
                  ariaLabel="Filter by Discipline"
                  placeholder="All Disciplines"
                  selectedKey={disciplineFilter}
                  options={[
                    { key: 'all', text: 'All Disciplines' },
                    ...infrastructureDisciplines.map(d => ({ key: d.key, text: d.text }))
                  ]}
                  onChange={(_, opt?: IDropdownOption) => setDisciplineFilter(String(opt?.key || 'all'))}
                />
              </div>
            </div>
          </div>
        )}
      </aside>

      {/* ZONE 2: Center Queue Table & Sticky Toolbar */}
      <div className={styles.workbenchCenter}>
        {slaRiskCount > 0 && (
          <div className={styles.slaBanner} role="alert">
            <Icon iconName="Warning" />
            <span>
              {slaRiskCount === 1
                ? '1 ticket in queue is approaching or exceeding target resolution window.'
                : `${slaRiskCount} tickets in queue are approaching or exceeding target resolution windows.`}
            </span>
          </div>
        )}

        {isAdmin && (
          <MessageBar messageBarType={MessageBarType.info} style={{ marginBottom: 10 }}>
            <strong>Administrator Control:</strong> Full cross-queue oversight and lead assignment privileges enabled across all teams and statuses.
          </MessageBar>
        )}

        <div className={styles.workbenchToolbar}>
          <div className={styles.searchBoxWrap}>
            <SearchBox
              ariaLabel="Search queue by reference, subject, or agent"
              placeholder="Search reference, subject, or agent…"
              value={query}
              onChange={(_, value) => setQuery(value || '')}
            />
          </div>

          <DefaultButton
            toggle
            checked={newestFirst}
            text={newestFirst ? 'Newest first' : 'Oldest first'}
            ariaLabel={`Sort order: ${newestFirst ? 'Newest first' : 'Oldest first'}`}
            disabled={busy || saving}
            onClick={() => setNewestFirst(v => !v)}
          />

          <DefaultButton
            toggle
            checked={compactDensity}
            text={compactDensity ? 'Compact rows' : 'Comfortable rows'}
            iconProps={{ iconName: 'AlignJustify' }}
            onClick={() => setCompactDensity(v => !v)}
          />

          <DefaultButton
            text="Refresh"
            iconProps={{ iconName: 'Refresh' }}
            disabled={busy || saving}
            onClick={() => { load().catch(() => undefined); }}
          />

          <DefaultButton
            text="Export CSV"
            iconProps={{ iconName: 'ExcelDocument' }}
            disabled={busy || saving || filtered.length === 0}
            onClick={() => {
              const csv = exportTicketsToCsv(filtered);
              const dateStr = new Date().toISOString().slice(0, 10);
              downloadCsv(`operations-workbench-export-${dateStr}.csv`, csv);
            }}
          />

          <DefaultButton
            toggle
            checked={showAgentStats}
            text="Agent Stats"
            iconProps={{ iconName: 'People' }}
            onClick={() => setShowAgentStats(v => !v)}
          />

          <button
            type="button"
            className={styles.paletteTriggerBtn}
            onClick={() => setIsCommandPaletteOpen(true)}
            title="Press ⌘K or Ctrl+K to open Command Palette"
          >
            <Icon iconName="Search" />
            <span>⌘K Quick Jump</span>
          </button>

          {onClearMetricFilter && metricFilter && metricFilter !== 'none' && (
            <DefaultButton
              text="Reset Metric Drilldown"
              iconProps={{ iconName: 'Clear' }}
              onClick={onClearMetricFilter}
            />
          )}
        </div>

      {showAgentStats && (
        <AgentStatsPanel
          items={scopedItems}
          now={now}
          scopeLabel={selectedTeamId === 'all' ? 'All Queues' : (distinctTeams.find(t => t.id === selectedTeamId)?.title || `Team ${selectedTeamId}`)}
        />
      )}

      {escalatedCount > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} style={{ marginBottom: 12 }}>
          ⚠️ <strong>{escalatedCount} unassigned ticket(s)</strong> have exceeded SLA response targets. Immediate assignment required.
          {workloadFilter !== 'escalated' && (
            <DefaultButton
              text="View Escalated"
              style={{ marginLeft: 12, height: 24, fontSize: 12 }}
              onClick={() => setWorkloadFilter('escalated')}
            />
          )}
        </MessageBar>
      )}

      {bulkFeedback && (
        <MessageBar
          messageBarType={MessageBarType.success}
          onDismiss={() => setBulkFeedback('')}
          style={{ marginBottom: 12 }}
        >
          {bulkFeedback}
        </MessageBar>
      )}

      {ticketId && !busy && !error && !items.some(t => t.id === ticketId) && (
        <MessageBar messageBarType={MessageBarType.warning}>
          This request is unavailable in the active team queues. It may be closed or in an unassigned team.
        </MessageBar>
      )}

      {error && (
        <MessageBar messageBarType={MessageBarType.error}>
          {error} Refresh the queue or retry the action.
        </MessageBar>
      )}

      {command?.receipt && (
        <MessageBar
          messageBarType={
            command.receipt.state === 'Applied'
              ? MessageBarType.success
              : command.receipt.state === 'Pending'
              ? MessageBarType.info
              : MessageBarType.warning
          }
        >
          {command.receipt.message}
          {command.receipt.state === 'Pending' ? (automaticChecksFinished ? ' Refresh the queue to check again.' : ' Checking for the result…') : ''}
        </MessageBar>
      )}

      {command && finished && (
        <DefaultButton text="Dismiss result" onClick={() => setCommand(undefined)} />
      )}

      {busy && !items.length ? (
        <div aria-label="Loading queue workbench" aria-busy="true">
          <Shimmer /><Shimmer /><Shimmer />
        </div>
      ) : (
        <>
          <p className={deskStyles.welcome}>
            Showing {filtered.length} of {items.length} queue items · {newestFirst ? 'Newest first' : 'Oldest first'}
          </p>

          {!filtered.length ? (
            <div className={styles.emptyState}>
              <Icon iconName="Inbox" style={{ fontSize: 32, marginBottom: 8, color: 'var(--desk-secondary, #605e5c)' }} />
              <h5>No requests match the active filters</h5>
              <p>Try resetting the team, priority, or status filters above.</p>
            </div>
          ) : (
            <div className={styles.tableScrollWrapper}>
              <table className={styles.workbenchTable} role="table" aria-label="Support Queue Tickets">
                <thead>
                  <tr>
                    <th style={{ width: 44, textAlign: 'center' }}>
                      <Checkbox
                        ariaLabel="Select all visible tickets"
                        checked={filtered.length > 0 && filtered.every(i => selectedTicketIds.has(i.id))}
                        indeterminate={filtered.some(i => selectedTicketIds.has(i.id)) && !filtered.every(i => selectedTicketIds.has(i.id))}
                        onChange={(_, checked) => {
                          if (checked) {
                            setSelectedTicketIds(new Set(filtered.map(i => i.id)));
                          } else {
                            setSelectedTicketIds(new Set());
                          }
                        }}
                      />
                    </th>
                    <th style={{ width: 140 }}>Reference</th>
                    <th>Subject &amp; Category</th>
                    <th style={{ width: 100 }}>Priority</th>
                    <th style={{ width: 130 }}>Status</th>
                    <th style={{ width: 150 }}>Assignee</th>
                    <th style={{ width: 120 }}>Team</th>
                    <th style={{ width: 130 }}>Created</th>
                    <th style={{ width: 60, textAlign: 'center' }}>Inspect</th>
                  </tr>
                </thead>
                <tbody>
                  {filtered.map(item => {
                    const isRowSelected = selectedTicketIds.has(item.id);
                    const isItemEscalated = isEscalatedUnassigned(item, now);
                    const isOpenActive = item.id === selectedId;

                    return (
                      <tr
                        key={item.id}
                        tabIndex={0}
                        className={`${styles.tableRow} ${getPriorityStripeClass(item.priority)} ${compactDensity ? styles.compactRow : ''} ${isRowSelected ? styles.tableRowChecked : ''} ${isOpenActive ? styles.tableRowActive : ''}`}
                        onClick={() => {
                          setSelectedId(item.id);
                          setActiveDrawerTab('overview');
                        }}
                        onKeyDown={e => {
                          if (e.key === 'Enter' || e.key === ' ') {
                            e.preventDefault();
                            setSelectedId(item.id);
                            setActiveDrawerTab('overview');
                          }
                        }}
                      >
                        <td style={{ textAlign: 'center' }} onClick={e => e.stopPropagation()}>
                          <Checkbox
                            ariaLabel={`Select ticket ${item.ticketNumber}`}
                            checked={isRowSelected}
                            onChange={(_, checked) => {
                              setSelectedTicketIds(prev => {
                                const next = new Set(prev);
                                if (checked) next.add(item.id);
                                else next.delete(item.id);
                                return next;
                              });
                            }}
                          />
                        </td>
                        <td>
                          <span className={styles.ticketRefNumber}>{item.ticketNumber}</span>
                          {isItemEscalated && (
                            <span className={styles.escalatedPill} title="Unassigned past target SLA window">
                              ⚠️ Escalated
                            </span>
                          )}
                          {(() => {
                            const isOpen = item.status !== 'Resolved' && item.status !== 'Closed';
                            if (!isOpen) return null;
                            const sla = computeSlaCountdown(item.created, item.priority, item.resolvedAt, now, item.categoryCode, item.appRequestType, item.appFeature, {
                              slaPausedAt: item.slaPausedAt,
                              slaPausedTotalSeconds: item.slaPausedTotalSeconds,
                              productHandoffState: item.productHandoffState,
                              dbaHandoffState: item.dbaHandoffState
                            });
                            return (
                              <span
                                className={sla.isPaused ? styles.slaUrgentPill : sla.isBreached ? styles.slaBreachedPill : sla.isUrgent ? styles.slaUrgentPill : styles.slaNormalPill}
                                title={`${sla.targetHours}h SLA target window · ${sla.label}`}
                              >
                                <Icon iconName={sla.isPaused ? 'Pause' : sla.isBreached ? 'Warning' : sla.isUrgent ? 'Clock' : 'Timer'} style={{ fontSize: 10, marginRight: 3 }} />
                                {sla.label}
                              </span>
                            );
                          })()}
                        </td>
                        <td>
                          <div className={styles.subjectCell}>
                            <span className={styles.subjectText}>{item.subject}</span>
                            <div style={{ display: 'flex', gap: '6px', alignItems: 'center', flexWrap: 'wrap' }}>
                              {item.categoryCode && (
                                <span className={styles.categoryCodeTag}>{item.categoryCode}</span>
                              )}
                              {item.onBehalfOf && (
                                <span className={styles.onBehalfText}>for {item.onBehalfOf}</span>
                              )}
                              {(() => {
                                const cloud = parseCloudProvisioningFromDescription(item.description);
                                if (!cloud || (!cloud.cloudProvider && !cloud.cloudEnvironment && !cloud.discipline)) return null;
                                const discOpt = infrastructureDisciplines.find(d => d.key === cloud.discipline);
                                return (
                                  <>
                                    {discOpt && (
                                      <span
                                        style={{
                                          fontSize: 10,
                                          padding: '1px 6px',
                                          borderRadius: 4,
                                          fontWeight: 600,
                                          backgroundColor: discOpt.badgeBg,
                                          color: discOpt.badgeColor,
                                          border: `1px solid ${discOpt.badgeColor}40`
                                        }}
                                      >
                                        {discOpt.text}
                                      </span>
                                    )}
                                    {cloud.cloudResourceAction && (
                                      <span
                                        style={{
                                          fontSize: 10,
                                          padding: '1px 6px',
                                          borderRadius: 4,
                                          fontWeight: 600,
                                          backgroundColor: cloud.cloudResourceAction === 'DecommissionResource' ? '#ffe4e6' : (cloud.cloudResourceAction === 'ModifyResource' ? '#fef3c7' : '#ecfdf5'),
                                          color: cloud.cloudResourceAction === 'DecommissionResource' ? '#9f1239' : (cloud.cloudResourceAction === 'ModifyResource' ? '#92400e' : '#065f46'),
                                          border: `1px solid currentColor`
                                        }}
                                      >
                                        {cloud.cloudResourceAction === 'DecommissionResource' ? 'Decommission' : (cloud.cloudResourceAction === 'ModifyResource' ? 'Modify' : 'New')}
                                      </span>
                                    )}
                                    {cloud.cloudProvider && (
                                      <span
                                        style={{
                                          fontSize: 10,
                                          padding: '1px 6px',
                                          borderRadius: 4,
                                          fontWeight: 600,
                                          backgroundColor: '#f3f4f6',
                                          color: '#1f2937',
                                          border: '1px solid #e5e7eb'
                                        }}
                                      >
                                        {cloud.cloudProvider}
                                      </span>
                                    )}
                                    {cloud.cloudEnvironment && (
                                      <span
                                        style={{
                                          fontSize: 10,
                                          padding: '1px 6px',
                                          borderRadius: 4,
                                          fontWeight: 600,
                                          backgroundColor: cloud.cloudEnvironment === 'Production' ? '#fee2e2' : '#e0f2fe',
                                          color: cloud.cloudEnvironment === 'Production' ? '#b91c1c' : '#0369a1',
                                          border: '1px solid currentColor'
                                        }}
                                      >
                                        {cloud.cloudEnvironment}
                                      </span>
                                    )}
                                  </>
                                );
                              })()}
                            </div>
                          </div>
                        </td>
                        <td>
                          <span className={`${deskStyles.priorityBadge} ${getPriorityClass(item.priority)}`}>
                            {item.priority}
                          </span>
                        </td>
                        <td>
                          <span className={`${deskStyles.statusBadge} ${getStatusClass(item.status)}`}>
                            {item.status}
                          </span>
                        </td>
                        <td>
                          {item.assignedToName ? (
                            <span className={styles.agentAssigned}>{item.assignedToName}</span>
                          ) : (
                            <span className={styles.agentUnassigned}>Unassigned</span>
                          )}
                        </td>
                        <td>
                          <span className={styles.teamTag}>{getTeamName(item.teamId)}</span>
                        </td>
                        <td>
                          <time dateTime={item.created} className={styles.tableTime}>
                            {new Date(item.created).toLocaleDateString('en-NG', { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' })}
                          </time>
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <button
                            type="button"
                            className={styles.viewDrawerBtn}
                            title="Inspect ticket in drawer"
                            aria-label={`Inspect ticket ${item.ticketNumber}`}
                            onClick={e => {
                              e.stopPropagation();
                              setSelectedId(item.id);
                              setActiveDrawerTab('overview');
                            }}
                          >
                            <Icon iconName="ChevronRight" />
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </>
      )}

      {/* Floating Bulk Actions Toolbar */}
      {selectedTicketIds.size > 0 && (
        <div className={styles.bulkActionBar} role="region" aria-label="Bulk actions toolbar">
          <div className={styles.bulkActionInfo}>
            <div className={styles.bulkCountCircle}>{selectedTicketIds.size}</div>
            <span>ticket{selectedTicketIds.size > 1 ? 's' : ''} selected</span>
          </div>
          <div className={styles.bulkActionButtons}>
            <PrimaryButton
              text={savingBulk ? 'Assigning…' : 'Bulk Assign to Me'}
              iconProps={{ iconName: 'Contact' }}
              disabled={savingBulk || busy}
              onClick={handleBulkAssignToMe}
            />
            <DefaultButton
              text="Export Selected CSV"
              iconProps={{ iconName: 'ExcelDocument' }}
              disabled={savingBulk || busy}
              onClick={handleExportSelectedCsv}
            />
            <DefaultButton
              text="Clear Selection"
              iconProps={{ iconName: 'Clear' }}
              disabled={savingBulk}
              onClick={() => setSelectedTicketIds(new Set())}
            />
          </div>
        </div>
      )}

      {/* End Zone 2: Center Queue */}
      </div>

      {/* ZONE 3: Right Split-Pane Ticket Inspector (Wide Viewports >= 1360px) */}
      {selected && isWideViewport && (
        <aside ref={inspectorRef} className={styles.inspectorSplitPane} aria-label="Ticket Inspector" tabIndex={-1}
          onKeyDown={event => {
            if (event.key === 'Escape' && !event.defaultPrevented) {
              event.stopPropagation();
              closeInspector();
            }
          }}>
          <div className={styles.inspectorSplitTopBar}>
            <span style={{ fontSize: 12, fontWeight: 700, color: '#003893' }}>Ticket Inspector</span>
            <button type="button" className={styles.inspectorSplitClose} onClick={closeInspector} aria-label="Close ticket inspector">
              Close
            </button>
          </div>
          <div className={styles.drawerHeader}>
            <div className={styles.drawerHeaderTop}>
              <span className={styles.drawerTicketRef}>{selected.ticketNumber}</span>
              <span className={`${deskStyles.statusBadge} ${getStatusClass(selected.status)}`}>{selected.status}</span>
              <span className={`${deskStyles.priorityBadge} ${getPriorityClass(selected.priority)}`}>{selected.priority}</span>
              <span className={styles.drawerTeamBadge}>{getTeamName(selected.teamId)}</span>
            </div>
            <h3 className={styles.drawerSubject}>{selected.subject}</h3>
            {(() => {
              const sla = computeSlaCountdown(selected.created, selected.priority, selected.resolvedAt, now, selected.categoryCode, selected.appRequestType, selected.appFeature, {
                slaPausedAt: selected.slaPausedAt,
                slaPausedTotalSeconds: selected.slaPausedTotalSeconds,
                productHandoffState: selected.productHandoffState,
                dbaHandoffState: selected.dbaHandoffState
              });
              const isOpen = selected.status !== 'Resolved' && selected.status !== 'Closed';
              return (
                <div className={styles.slaProgressWrapper} role="region" aria-label="SLA Resolution Health">
                  <div className={styles.slaProgressLabels}>
                    <span className={styles.slaTargetLabel}>
                      <Icon iconName={sla.isPaused ? 'Pause' : sla.isBreached ? 'Warning12' : sla.isUrgent ? 'Clock' : 'CheckMark'} style={{ marginRight: 5, color: sla.isPaused ? '#b45309' : sla.isBreached ? '#d13438' : sla.isUrgent ? '#ff8c00' : '#107c10' }} />
                      <strong>SLA Target:</strong> {sla.targetHours}h Window ({selected.categoryCode === 'APPSUPPORT' && selected.appFeature ? selected.appFeature : (selected.priority || 'P3')})
                    </span>
                    <span className={`${styles.slaCountdownLabel} ${sla.isPaused ? styles.slaTextUrgent : sla.isBreached ? styles.slaTextBreached : sla.isUrgent ? styles.slaTextUrgent : styles.slaTextNormal}`}>
                      {isOpen ? sla.label : sla.isBreached ? 'Resolved (SLA Breached)' : 'Resolved within SLA'}
                    </span>
                  </div>
                  {isOpen && (
                    <div className={styles.slaProgressBarTrack}>
                      <div
                        className={`${styles.slaProgressBarFill} ${sla.isPaused ? styles.slaBarUrgent : sla.isBreached ? styles.slaBarBreached : sla.isUrgent ? styles.slaBarUrgent : styles.slaBarNormal}`}
                        style={{ width: `${sla.percentRemaining}%` }}
                      />
                    </div>
                  )}
                </div>
              );
            })()}
            <div className={styles.drawerHeaderMeta}>
              <span><strong>Created:</strong> {new Date(selected.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</span>
              <span>·</span>
              <span><strong>Assignee:</strong> {selected.assignedToName || 'Unassigned'}</span>
            </div>
          </div>
          <div className={styles.inspectorTabs}>
            <Pivot
              aria-label="Ticket Inspection Tabs"
              selectedKey={activeDrawerTab}
              onLinkClick={item => item && setActiveDrawerTab(item.props.itemKey || 'overview')}
              styles={{ root: { marginBottom: 14 } }}
            >
              <PivotItem headerText="Overview" itemKey="overview" itemIcon="Info" />
              <PivotItem headerText="Activity" itemKey="activity" itemIcon="Comment" />
              {(selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType || selected.escalatedTeamId === 37 || (selected.dbaHandoffState && selected.dbaHandoffState !== 'None')) && (
                <PivotItem headerText="Escalations" itemKey="handoff" itemIcon="EngineeringGroup" />
              )}
              <PivotItem headerText="Triage" itemKey="triage" itemIcon="ComplianceCheck" />
            </Pivot>
          </div>
          <div className={styles.inspectorScrollBody} key={`${selected.id}-${activeDrawerTab}`}>
            {activeDrawerTab === 'overview' && (
              <div className={styles.tabSection}>
                <div className={styles.descBox}>
                  <h5 className={styles.descHeading}>Issue Description</h5>
                  <p className={deskStyles.description}>{selected.description}</p>
                </div>
                <HardwareSummary {...selected} />
                {buildTeamsChatUrl(selected) && (
                  <div style={{ margin: '10px 0' }}>
                    <DefaultButton
                      text="Chat in Teams"
                      iconProps={{ iconName: 'TeamsLogo' }}
                      href={buildTeamsChatUrl(selected)}
                      target="_blank"
                      rel="noopener noreferrer"
                      styles={{ root: { borderColor: '#6264a7', color: '#464775' } }}
                    />
                  </div>
                )}
                <ApprovalHistoryPanel ticket={selected} />
                {selected.categoryCode === 'DATAHANDLING' && parseDataHandlingFromDescription(selected.description) && (
                  <DataHandlingSummary details={parseDataHandlingFromDescription(selected.description)!} />
                )}
                <SoftwareSummary {...selected} />
                <M365Summary {...selected} />
                <AccessSummary {...selected} />
                <UserAdminSummary {...selected} />
                <NetworkSummary {...selected} />
                <ApplicationSupportSummary {...selected} />
                <ChangeRequestSummary {...selected} />
                <HROnboardingSummary {...selected} />
                <CloudProvisioningSummary {...selected} />
                <ChangeTriageDispatchPanel
                  currentUserName={currentUserName}
                  key={`split-change-dispatch-${selected.id}`}
                  service={service}
                  ticket={selected}
                  currentUserEmail={currentUserEmail}
                  onUpdated={load}
                />
                <div style={{ marginTop: 14 }}>
                  <h5 className={styles.descHeading}>Attachments</h5>
                  <TicketAttachments key={`split-attachments-${selected.id}`} service={service} ticketId={selected.id} allowUpload={!selected.isOwnRequest && ['New', 'Assigned', 'In Progress'].indexOf(selected.status) >= 0} />
                </div>
              </div>
            )}
            {activeDrawerTab === 'activity' && (
              <div className={styles.tabSection}>
                <div className={styles.threadBlock}>
                  <h5 className={styles.threadBlockTitle}><Icon iconName="Comment" /> Public Conversation (Visible to Requester)</h5>
                  <MessageThread key={`split-public-${selected.id}`} service={service} ticketId={selected.id} allowPost={['New', 'Assigned', 'In Progress'].indexOf(selected.status) >= 0} macroContext={{ requesterName: selected.onBehalfOf || selected.requesterName, ticketRef: selected.ticketNumber, agentName: selected.assignedToName || currentUserEmail }} />
                </div>
                <div className={styles.threadBlockInternal}>
                  <h5 className={styles.threadBlockTitleInternal}><Icon iconName="Lock" /> Confidential Staff Notes (IT &amp; Ops Only)</h5>
                  <MessageThread key={`split-internal-${selected.id}`} service={service} ticketId={selected.id} internal allowPost={!selected.isOwnRequest && ['New', 'Assigned', 'In Progress'].indexOf(selected.status) >= 0} />
                </div>
              </div>
            )}
            {activeDrawerTab === 'handoff' && (selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType || selected.escalatedTeamId === 37 || (selected.dbaHandoffState && selected.dbaHandoffState !== 'None')) && (
              <div className={styles.tabSection}>
                {(selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType) && (
                  <ProductHandoff key={`split-product-${selected.id}`} service={service} ticket={selected} currentUserEmail={currentUserEmail} refreshQueue={load} />
                )}
                <DbaHandoff key={`split-dba-${selected.id}`} service={service} ticket={selected} refreshQueue={load} />
              </div>
            )}
            {activeDrawerTab === 'triage' && (
              <div className={styles.tabSection}>
                <div className={styles.triageCard}>
                  <h5>Queue Assignment &amp; Ownership</h5>
                  {selected.isOwnRequest ? (
                    <MessageBar>This is your request. Another agent must handle it.</MessageBar>
                  ) : (
                    ((unassigned || canReassign) || (isSelectedCommand && !command?.receipt)) && (
                      <div className={deskStyles.assignmentActions}>
                        {unassigned && (
                          <PrimaryButton text="Assign to me" disabled={saving || commandPending} onClick={() => { assign().catch(() => undefined); }} />
                        )}
                        {selected.canAssignToAgent && (
                          <AssignmentPicker key={selected.id} service={service} ticket={selected} disabled={saving || commandPending} onAssign={agentId => { assign(agentId).catch(() => undefined); }} />
                        )}
                      </div>
                    )
                  )}
                </div>
                <div className={styles.triageCard}>
                  <h5>Priority &amp; Impact Reassessment</h5>
                  <ImpactAssessment key={`split-impact-${selected.id}`} service={service} ticket={selected} refreshQueue={load} />
                </div>
                <div className={styles.triageCard}>
                  <h5>Fulfillment &amp; Resolution Dispatch</h5>
                  <Resolution key={`split-res-${selected.id}`} service={service} ticket={selected} refreshQueue={load} onOptimisticResolve={handleOptimisticResolve} assignmentPending={isSelectedCommand && commandPending} />
                </div>
              </div>
            )}
          </div>
        </aside>
      )}

      {/* Slide-Over Inspection Drawer (Narrow Viewports < 1360px) */}
      <Panel
        className={styles.inspectorDrawer}
        isOpen={!!selected && !isWideViewport}
        onDismiss={closeInspector}
        type={PanelType.custom}
        customWidth="min(700px, 100vw)"
        closeButtonAriaLabel="Close ticket details"
        headerText={selected?.subject}
        onRenderHeader={(_panelProps, _defaultRender, headerTextId?: string) => (
          selected ? (
            <div className={styles.drawerHeader}>
              <div className={styles.drawerHeaderTop}>
                <span className={styles.drawerTicketRef}>{selected.ticketNumber}</span>
                <span className={`${deskStyles.statusBadge} ${getStatusClass(selected.status)}`}>{selected.status}</span>
                <span className={`${deskStyles.priorityBadge} ${getPriorityClass(selected.priority)}`}>{selected.priority}</span>
                <span className={styles.drawerTeamBadge}>{getTeamName(selected.teamId)}</span>
              </div>
              <h3 id={headerTextId} className={styles.drawerSubject}>{selected.subject}</h3>

              {/* Freshservice-style Dynamic SLA Health Countdown Bar */}
              {(() => {
                const sla = computeSlaCountdown(selected.created, selected.priority, selected.resolvedAt, now, selected.categoryCode, selected.appRequestType, selected.appFeature, {
                  slaPausedAt: selected.slaPausedAt,
                  slaPausedTotalSeconds: selected.slaPausedTotalSeconds,
                  productHandoffState: selected.productHandoffState,
                  dbaHandoffState: selected.dbaHandoffState
                });
                const isOpen = selected.status !== 'Resolved' && selected.status !== 'Closed';
                return (
                  <div className={styles.slaProgressWrapper} role="region" aria-label="SLA Resolution Health">
                    <div className={styles.slaProgressLabels}>
                      <span className={styles.slaTargetLabel}>
                        <Icon iconName={sla.isPaused ? 'Pause' : sla.isBreached ? 'Warning12' : sla.isUrgent ? 'Clock' : 'CheckMark'} style={{ marginRight: 5, color: sla.isPaused ? '#b45309' : sla.isBreached ? '#d13438' : sla.isUrgent ? '#ff8c00' : '#107c10' }} />
                        <strong>SLA Target:</strong> {sla.targetHours}h Window ({selected.categoryCode === 'APPSUPPORT' && selected.appFeature ? selected.appFeature : (selected.priority || 'P3')})
                      </span>
                      <span className={`${styles.slaCountdownLabel} ${sla.isPaused ? styles.slaTextUrgent : sla.isBreached ? styles.slaTextBreached : sla.isUrgent ? styles.slaTextUrgent : styles.slaTextNormal}`}>
                        {isOpen ? sla.label : sla.isBreached ? 'Resolved (SLA Breached)' : 'Resolved within SLA'}
                      </span>
                    </div>
                    {isOpen && (
                      <div className={styles.slaProgressBarTrack}>
                        <div
                          className={`${styles.slaProgressBarFill} ${sla.isPaused ? styles.slaBarUrgent : sla.isBreached ? styles.slaBarBreached : sla.isUrgent ? styles.slaBarUrgent : styles.slaBarNormal}`}
                          style={{ width: `${sla.percentRemaining}%` }}
                        />
                      </div>
                    )}
                  </div>
                );
              })()}
              <div className={styles.drawerHeaderMeta}>
                <span><strong>Created:</strong> {new Date(selected.created).toLocaleString('en-NG', { timeZone: 'Africa/Lagos' })}</span>
                <span>·</span>
                <span><strong>Assignee:</strong> {selected.assignedToName || 'Unassigned'}</span>
              </div>
            </div>
          ) : <div />
        )}
      >
        {selected && (
          <div className={styles.drawerBody}>
            <div className={styles.inspectorTabs}>
            <Pivot
              aria-label="Ticket Inspection Tabs"
              selectedKey={activeDrawerTab}
              onLinkClick={item => item && setActiveDrawerTab(item.props.itemKey || 'overview')}
              styles={{
                root: { marginBottom: 16 }
              }}
            >
              <PivotItem headerText="Overview" itemKey="overview" itemIcon="Info" />
              <PivotItem headerText="Activity" itemKey="activity" itemIcon="Comment" />
              {(selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType || selected.escalatedTeamId === 37 || (selected.dbaHandoffState && selected.dbaHandoffState !== 'None')) && (
                <PivotItem headerText="Escalations" itemKey="handoff" itemIcon="EngineeringGroup" />
              )}
              <PivotItem headerText="Triage" itemKey="triage" itemIcon="ComplianceCheck" />
            </Pivot>
            </div>

            <div className={styles.inspectorScrollBody} key={`${selected.id}-${activeDrawerTab}`}>
            {/* TAB 1: Overview & Specs */}
            {activeDrawerTab === 'overview' && (
              <div className={styles.tabSection}>
                {isEscalatedUnassigned(selected, now) && (
                  <MessageBar messageBarType={MessageBarType.severeWarning} style={{ marginBottom: 12 }}>
                    ⚠️ <strong>Unassigned Escalation:</strong> This ticket has remained unassigned past the SLA target ({selected.categoryCode === 'APPSUPPORT' ? '>10 minutes' : selected.priority === 'P1' || selected.priority === 'P2' ? '>30 minutes' : '>4 hours'}). Immediate triage required.
                  </MessageBar>
                )}

                {/* Requester & Context Persona Card */}
                <div className={styles.specsPersonaCard}>
                  <div className={styles.specsPersonaRow}>
                    <div className={styles.specsField}>
                      <span className={styles.specsLabel}>Who is affected?</span>
                      <span className={styles.specsVal}>{affectedAudienceLabel(selected.affectedAudience) || 'Direct requester'}</span>
                    </div>
                    {selected.requestType && (
                      <div className={styles.specsField}>
                        <span className={styles.specsLabel}>Classification</span>
                        <span className={styles.specsVal}>{selected.requestType}</span>
                      </div>
                    )}
                    {selected.changeRequestRef && (
                      <div className={styles.specsField}>
                        <span className={styles.specsLabel}>RFC Reference</span>
                        <span className={styles.specsVal}>{selected.changeRequestRef}</span>
                      </div>
                    )}
                    {selected.onBehalfOf && (
                      <div className={styles.specsField}>
                        <span className={styles.specsLabel}>Raised on behalf of</span>
                        <span className={styles.specsVal}>{selected.onBehalfOf}</span>
                      </div>
                    )}
                  </div>
                </div>

                <div className={styles.descBox}>
                  <h5 className={styles.descHeading}>Issue Description</h5>
                  <p className={deskStyles.description}>{selected.description}</p>
                </div>

                {/* Domain Summary Specs */}
                <HardwareSummary {...selected} />
                {buildTeamsChatUrl(selected) && (
                  <div style={{ margin: '10px 0' }}>
                    <DefaultButton
                      text="Chat in Teams"
                      iconProps={{ iconName: 'TeamsLogo' }}
                      href={buildTeamsChatUrl(selected)}
                      target="_blank"
                      rel="noopener noreferrer"
                      styles={{ root: { borderColor: '#6264a7', color: '#464775' } }}
                    />
                  </div>
                )}
                <ApprovalHistoryPanel ticket={selected} />
                {selected.categoryCode === 'DATAHANDLING' && parseDataHandlingFromDescription(selected.description) && (
                  <DataHandlingSummary details={parseDataHandlingFromDescription(selected.description)!} />
                )}
                <SoftwareSummary {...selected} />
                <M365Summary {...selected} />
                <AccessSummary {...selected} />
                <UserAdminSummary {...selected} />
                <NetworkSummary {...selected} />
                <ApplicationSupportSummary {...selected} />
                <ChangeRequestSummary {...selected} />
                <HROnboardingSummary {...selected} />
                <CloudProvisioningSummary {...selected} />
                <ChangeTriageDispatchPanel
                  currentUserName={currentUserName}
                  key={`split-change-dispatch-${selected.id}`}
                  service={service}
                  ticket={selected}
                  currentUserEmail={currentUserEmail}
                  onUpdated={load}
                />

                <div style={{ marginTop: 16 }}>
                  <h5 className={styles.descHeading}>Attachments</h5>
                  <TicketAttachments
                    key={`attachments-${selected.id}`}
                    service={service}
                    ticketId={selected.id}
                    allowUpload={!selected.isOwnRequest && ['New', 'Assigned', 'In Progress'].indexOf(selected.status) >= 0}
                  />
                </div>
              </div>
            )}

            {/* TAB 2: Activity & Notes */}
            {activeDrawerTab === 'activity' && (
              <div className={styles.tabSection}>
                <div className={styles.threadBlock}>
                  <h5 className={styles.threadBlockTitle}>
                    <Icon iconName="Comment" /> Public Conversation (Visible to Requester)
                  </h5>
                  <MessageThread
                    key={`public-${selected.id}`}
                    service={service}
                    ticketId={selected.id}
                    allowPost={['New', 'Assigned', 'In Progress'].indexOf(selected.status) >= 0}
                    macroContext={{
                      requesterName: selected.onBehalfOf || selected.requesterName,
                      ticketRef: selected.ticketNumber,
                      agentName: selected.assignedToName || currentUserEmail
                    }}
                  />
                </div>

                <div className={styles.threadBlockInternal}>
                  <h5 className={styles.threadBlockTitleInternal}>
                    <Icon iconName="Lock" /> Confidential Staff Notes (IT &amp; Ops Only)
                  </h5>
                  <MessageThread
                    key={`internal-${selected.id}`}
                    service={service}
                    ticketId={selected.id}
                    internal
                    allowPost={!selected.isOwnRequest && ['New', 'Assigned', 'In Progress'].indexOf(selected.status) >= 0}
                  />
                </div>
              </div>
            )}

            {/* TAB 3: Escalations (Eng / DBA) */}
            {activeDrawerTab === 'handoff' && (selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType || selected.escalatedTeamId === 37 || (selected.dbaHandoffState && selected.dbaHandoffState !== 'None')) && (
              <div className={styles.tabSection}>
                {(selected.categoryCode === 'APPSUPPORT' || !!selected.appRequestType) && (
                  <ProductHandoff
                    key={`product-${selected.id}`}
                    service={service}
                    ticket={selected}
                    currentUserEmail={currentUserEmail}
                    refreshQueue={load}
                  />
                )}
                <DbaHandoff
                  key={`dba-${selected.id}`}
                  service={service}
                  ticket={selected}
                  refreshQueue={load}
                />
              </div>
            )}

            {/* TAB 4: Triage & Resolution */}
            {activeDrawerTab === 'triage' && (
              <div className={styles.tabSection}>
                {/* Assignment Section */}
                <div className={styles.triageCard}>
                  <h5>Queue Assignment &amp; Ownership</h5>
                  {isSelectedCommand && commandPending && (
                    <div style={{
                      padding: '8px 12px',
                      backgroundColor: '#eff6fc',
                      border: '1px solid #003893',
                      borderRadius: 8,
                      display: 'flex',
                      alignItems: 'center',
                      gap: 8,
                      marginBottom: 10
                    }}>
                      <Spinner size={SpinnerSize.small} />
                      <span style={{ fontSize: 12, color: '#003893', fontWeight: 600 }}>
                        {command?.agentId === undefined
                          ? 'Assigning to you… Synchronizing with SharePoint in background.'
                          : 'Assigning to agent… Synchronizing with SharePoint in background.'}
                      </span>
                    </div>
                  )}
                  {isSelectedCommand && command?.receipt?.state === 'Applied' && (
                    <div style={{
                      padding: '8px 12px',
                      backgroundColor: '#f0f9f1',
                      border: '1.5px solid #107c10',
                      borderRadius: 8,
                      display: 'flex',
                      alignItems: 'center',
                      gap: 8,
                      marginBottom: 10
                    }}>
                      <span style={{ fontSize: 12, color: '#107c10', fontWeight: 600 }}>
                        ✓ {command.receipt.message || `Successfully assigned to ${selected.assignedToName || 'agent'}.`}
                      </span>
                    </div>
                  )}
                  {selected.isOwnRequest ? (
                    <MessageBar>This is your request. Another agent must handle it.</MessageBar>
                  ) : (
                    ((unassigned || canReassign) || (isSelectedCommand && !command?.receipt)) && (
                      <div className={deskStyles.assignmentActions}>
                        {isSelectedCommand && !command?.receipt ? (
                          <PrimaryButton
                            text={saving ? 'Saving assignment…' : 'Retry assignment'}
                            disabled={saving}
                            onClick={() => { assign().catch(() => undefined); }}
                          />
                        ) : (
                          <>
                            {unassigned && (
                              <PrimaryButton
                                text="Assign to me"
                                styles={{
                                  root: { backgroundColor: '#003893', borderColor: '#003893', color: '#ffffff', fontWeight: 600, borderRadius: '9999px' },
                                  rootHovered: { backgroundColor: '#002868', borderColor: '#002868', color: '#ffffff' },
                                  rootPressed: { backgroundColor: '#f05a00', borderColor: '#f05a00', color: '#ffffff' },
                                  rootDisabled: { backgroundColor: '#f3f2f1', borderColor: '#c8c6c4', color: '#605e5c' }
                                }}
                                disabled={saving || commandPending}
                                onClick={() => { assign().catch(() => undefined); }}
                              />
                            )}
                            {selected.canAssignToAgent && (
                              <AssignmentPicker
                                key={selected.id}
                                service={service}
                                ticket={selected}
                                disabled={saving || commandPending}
                                onAssign={agentId => { assign(agentId).catch(() => undefined); }}
                              />
                            )}
                          </>
                        )}
                      </div>
                    )
                  )}
                </div>

                {/* Impact Assessment */}
                <div className={styles.triageCard}>
                  <h5>Priority &amp; Impact Reassessment</h5>
                  <ImpactAssessment key={selected.id} service={service} ticket={selected} refreshQueue={load} />
                </div>

                {/* Resolution */}
                <div className={styles.triageCard}>
                  <h5>Fulfillment &amp; Resolution Dispatch</h5>
                  <Resolution key={`resolution-${selected.id}`} service={service} ticket={selected} refreshQueue={load} onOptimisticResolve={handleOptimisticResolve} assignmentPending={isSelectedCommand && commandPending} />
                </div>
              </div>
            )}
            </div>
          </div>
        )}
      </Panel>

      <CommandPalette
        isOpen={isCommandPaletteOpen}
        onDismiss={() => setIsCommandPaletteOpen(false)}
        tickets={items}
        onSelectTicket={id => {
          setSelectedId(id);
          setActiveDrawerTab('overview');
        }}
        onSelectMetricFilter={metric => {
          if (onClearMetricFilter && metricFilter) onClearMetricFilter();
          if (metric === 'unassigned') setWorkloadFilter('unassigned');
          else if (metric === 'mine') setWorkloadFilter('mine');
          else if (metric === 'highPriority') { setWorkloadFilter('all'); setPriorityFilter('P1_P2'); }
          else if (metric === 'slaRisk') setWorkloadFilter('escalated');
          else if (metric === 'backlog') { setWorkloadFilter('all'); setPriorityFilter(''); setStatusFilter(''); }
        }}
        onSelectTeam={teamId => {
          setSelectedTeamId(teamId);
        }}
        onExportCsv={() => {
          const csv = exportTicketsToCsv(filtered);
          const dateStr = new Date().toISOString().slice(0, 10);
          downloadCsv(`operations-workbench-export-${dateStr}.csv`, csv);
        }}
      />
    </div>
  );
}
