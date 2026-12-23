import { ThemeProvider } from '@fluentui/react';
import { createExampleOrgFluentTheme, getExampleOrgCssVariables } from '../../../designSystem/fluentTheme';
import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, Spinner } from '@fluentui/react';
import AppShellHeader, { AppShellTab } from '../../serviceDesk/components/AppShellHeader';
import { IServiceDeskOperationsProps } from './IServiceDeskOperationsProps';
import { OperationsMetrics, queueTicketFromSearch } from '../../serviceDesk/domain/tickets';
import OperationsMetricsCards, { MetricFilterType } from './OperationsMetricsCards';
import MaintenanceCalendar from './MaintenanceCalendar';
import ChangeRegister from './ChangeRegister';
import QueueWorkbench from './QueueWorkbench';
import AgentsQueuesDashboard from './AgentsQueuesDashboard';
import ApprovalsDashboard from './ApprovalsDashboard';
import AdminDashboard from '../../serviceDesk/components/AdminDashboard';
import styles from './ServiceDeskOperations.module.scss';

type OperationsSection = 'register' | 'workbench' | 'agents' | 'approvals' | 'calendar' | 'admin';

export default function ServiceDeskOperations(props: IServiceDeskOperationsProps): React.ReactElement {
  const [initialTicketId] = React.useState(() => queueTicketFromSearch(window.location.search));
  const [section, setSection] = React.useState<OperationsSection>(() => {
    const raw = new URLSearchParams(window.location.search).get('view');
    return raw === 'register' ? 'register' : raw === 'admin' ? 'admin' : raw === 'calendar' ? 'calendar' : raw === 'approvals' ? 'approvals' : raw === 'agents' ? 'agents' : 'workbench';
  });

  const [activeMetricFilter, setActiveMetricFilter] = React.useState<MetricFilterType>('none');
  const [isAuthorized, setIsAuthorized] = React.useState<boolean>();
  const [isAdminUser, setIsAdminUser] = React.useState<boolean>(false);
  const [accessError, setAccessError] = React.useState('');
  const [metrics, setMetrics] = React.useState<OperationsMetrics>();
  const [loadingMetrics, setLoadingMetrics] = React.useState(false);

  const handleSelectMetricFilter = React.useCallback((filter: MetricFilterType) => {
    setActiveMetricFilter(filter);
    if (filter !== 'none') {
      setSection('workbench');
    }
  }, []);

  const checkAccess = React.useCallback(async (): Promise<void> => {
    setAccessError('');
    try {
      const [agentTeams, isAdmin] = await Promise.all([
        props.ticketService.getAgentTeams(),
        props.ticketService.isAdminUser()
      ]);
      setIsAdminUser(isAdmin);
      setIsAuthorized(agentTeams.length > 0 || isAdmin);
    } catch {
      setIsAuthorized(false);
      setIsAdminUser(false);
      setAccessError('Could not verify operations permissions. Contact the IT Service Desk administrator.');
    }
  }, [props.ticketService]);

  const loadMetrics = React.useCallback(async (): Promise<void> => {
    setLoadingMetrics(true);
    try {
      const data = await props.ticketService.getOperationsMetrics();
      setMetrics(data);
    } catch {
      // Metrics read is non-blocking; UI degrades gracefully to zero counters
    } finally {
      setLoadingMetrics(false);
    }
  }, [props.ticketService]);

  React.useEffect(() => {
    checkAccess().catch(() => undefined);
  }, [checkAccess]);

  React.useEffect(() => {
    if (isAuthorized) {
      loadMetrics().catch(() => undefined);
    }
  }, [isAuthorized, loadMetrics]);

  const sitePagesMatch = window.location.pathname.match(/^(.*\/SitePages\/)/i);
  const basePagePath = sitePagesMatch ? sitePagesMatch[1] : `${window.location.pathname.replace(/\/+$/, '')}/SitePages/`;
  const portalUrl = `${basePagePath}ServiceDesk.aspx`;
  const permissionsUrl = `${basePagePath}Permissions.aspx`;

  if (isAuthorized === undefined) {
    return (
      <ThemeProvider theme={createExampleOrgFluentTheme('holdings', 'workbench')}><section style={getExampleOrgCssVariables('holdings', 'workbench')} className={styles.operationsDesk} aria-label="Loading IT Operations">
        <div className={styles.opsCenteredState}>
          <Spinner label="Verifying support team credentials and operations access…" />
        </div>
      </section></ThemeProvider>
    );
  }

  if (isAuthorized === false) {
    return (
      <ThemeProvider theme={createExampleOrgFluentTheme('holdings', 'workbench')}><section style={getExampleOrgCssVariables('holdings', 'workbench')} className={styles.operationsDesk} aria-label="Access Restricted">
        <AppShellHeader
          workspaceTitle="Agent & Operations Console"
          tabs={[]}
          activeTab=""
          onSelectTab={() => undefined}
          switcher={{ label: 'Employee Portal', href: portalUrl, direction: 'toPortal' }}
          userDisplayName={props.userDisplayName}
        />
        <div className={styles.opsBody}>
          <MessageBar messageBarType={MessageBarType.warning}>
            Access to the Operations &amp; Governance Hub is restricted to designated support agents, team leads, and IT administrators.
            If you are an employee looking to raise or track a ticket, please visit the{' '}
            <a href={portalUrl}>IT Service Desk Portal</a>.
          </MessageBar>
          {accessError && (
            <div style={{ marginTop: 12 }}>
              <DefaultButton text="Retry Access Verification" onClick={() => { checkAccess().catch(() => undefined); }} />
            </div>
          )}
        </div>
      </section></ThemeProvider>
    );
  }

  const tabs: AppShellTab[] = [
    { key: 'workbench', label: 'Ticket Queues', badge: metrics?.openCount },
    { key: 'agents', label: 'Agents & Queues' },
    { key: 'approvals', label: 'Approvals & Governance', badge: metrics?.pendingApprovalCount },
    ...(isAdminUser ? [{ key: 'register', label: 'Change Register' }] : []),
    { key: 'calendar', label: 'Maintenance Calendar' },
    { key: 'admin', label: 'Administration' }
  ];

  return (
    <ThemeProvider theme={createExampleOrgFluentTheme('holdings', 'workbench')}><section style={getExampleOrgCssVariables('holdings', 'workbench')} className={styles.operationsDesk} aria-label="ExampleOrg IT Operations & Governance">
      <AppShellHeader
        workspaceTitle="Agent & Operations Console"
        tabs={tabs}
        activeTab={section}
        onSelectTab={(key: string) => setSection(key as OperationsSection)}
        onRefresh={() => { loadMetrics().catch(() => undefined); }}
        refreshing={loadingMetrics}
        primaryAction={{
          label: 'New Ticket',
          onClick: () => { window.location.href = portalUrl; }
        }}
        secondaryLink={isAdminUser ? { label: 'Access Control', href: permissionsUrl } : undefined}
        switcher={{ label: 'Employee Portal', href: portalUrl, direction: 'toPortal' }}
        userDisplayName={props.userDisplayName}
      />

      {/* Compact Operational KPI Telemetry Strip */}
      <OperationsMetricsCards
        metrics={metrics}
        loading={loadingMetrics}
        activeFilter={activeMetricFilter}
        onSelectFilter={handleSelectMetricFilter}
      />

      <div className={styles.content}>
        {section === 'register' && (isAdminUser ? <ChangeRegister service={props.ticketService} /> :
          <MessageBar>Governance access required.</MessageBar>)}
        <div style={{ display: section === 'workbench' ? undefined : 'none' }} className={styles.workbenchTabWrap}>
          <QueueWorkbench
            service={props.ticketService}
            ticketId={initialTicketId}
            currentUserEmail={props.currentUserEmail}
            currentUserName={props.userDisplayName}
            metricFilter={activeMetricFilter}
            onClearMetricFilter={() => setActiveMetricFilter('none')}
          />
        </div>
        <div style={{ display: section === 'approvals' ? undefined : 'none' }} className={styles.opsTabPad}>
          <ApprovalsDashboard service={props.ticketService} currentUserEmail={props.currentUserEmail} currentUserName={props.userDisplayName} />
        </div>
        {section === 'agents' && (
          <div className={styles.opsTabPad}>
            <AgentsQueuesDashboard
              service={props.ticketService}
              onOpenTicket={id => {
                const url = new URL(window.location.href);
                url.searchParams.set('ticket', String(id));
                window.history.replaceState({}, '', url.toString());
                setSection('workbench');
              }}
            />
          </div>
        )}
        <div style={{ display: section === 'calendar' ? undefined : 'none' }} className={styles.opsTabPad}>
          <MaintenanceCalendar service={props.ticketService} />
        </div>
        <div style={{ display: section === 'admin' ? undefined : 'none' }} className={styles.opsTabPad}>
          <AdminDashboard service={props.ticketService} currentUserEmail={props.currentUserEmail} />
        </div>
      </div>

      <footer className={styles.footer}>
        <span>ExampleOrg IT Helpdesk · Operations and Governance Console</span>
        <span>Confidential · Authorized Support Personnel Only</span>
      </footer>
    </section></ThemeProvider>
  );
}
