import RfcDecisionReview from './RfcDecisionReview';
import { ThemeProvider } from '@fluentui/react';
import { createExampleOrgFluentTheme, getExampleOrgCssVariables } from '../../../designSystem/fluentTheme';
import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType } from '@fluentui/react';
import AppShellHeader from './AppShellHeader';
import PortalHome from './PortalHome';
import RequestIntake from './RequestIntake';
import MyRequests from './MyRequests';
import MyApprovals from './MyApprovals';
import SolutionsView from './SolutionsView';
import ErrorBoundary from './ErrorBoundary';
import styles from './ServiceDesk.module.scss';
import { queueTicketFromSearch } from '../domain/tickets';
import { IServiceDeskProps } from './IServiceDeskProps';

type Section = 'home' | 'overview' | 'requests' | 'approvals' | 'solutions';

const sections: Record<Section, { title: string; description: string }> = {
  home: {
    title: 'Self-Service Portal',
    description: 'Report an issue, request a service, or browse troubleshooting solutions.'
  },
  overview: {
    title: 'Request support',
    description: 'Submit a private request and receive a ticket reference.'
  },
  requests: {
    title: 'My requests',
    description: 'Track your submissions and check routing progress.'
  },
  approvals: {
    title: 'My approvals',
    description: 'Review and decide requests requiring your line-manager approval.'
  },
  solutions: {
    title: 'Knowledge Base & Solutions',
    description: 'Self-service troubleshooting guides for common ExampleOrg IT systems.'
  }
};

export default function ServiceDesk(props: IServiceDeskProps): React.ReactElement<IServiceDeskProps> {
  const [initialView] = React.useState(() => new URLSearchParams(window.location.search).get('view') || '');
  const [queueTicketId, setQueueTicketId] = React.useState(() => queueTicketFromSearch(window.location.search));
  const [requestId, setRequestId] = React.useState<number | undefined>(() => {
    const raw = new URLSearchParams(window.location.search).get('request');
    const n = raw && /^[1-9][0-9]{0,9}$/.test(raw) ? Number(raw) : undefined;
    return n !== undefined && n <= 2147483647 ? n : undefined;
  });
  const [section, setSection] = React.useState<Section>(() =>
    initialView === 'approvals' ? 'approvals'
      : initialView === 'solutions' ? 'solutions'
      : initialView === 'catalog' ? 'overview'
      : requestId ? 'requests'
      : 'home'
  );
  const [catalogMode, setCatalogMode] = React.useState<'all' | 'incident' | 'service'>('all');
  const [initialCategoryCode, setInitialCategoryCode] = React.useState<string | undefined>(undefined);
  const [initialStatusFilter, setInitialStatusFilter] = React.useState<string | undefined>(undefined);
  const [selectedSolutionId, setSelectedSolutionId] = React.useState<string | undefined>(undefined);
  const [requestsOpened, setRequestsOpened] = React.useState(!!requestId);
  React.useEffect(() => { if (section === 'requests') setRequestsOpened(true); }, [section]);
  const [revision, setRevision] = React.useState(0);
  const [agent, setAgent] = React.useState<boolean>();
  const [isAdmin, setIsAdmin] = React.useState<boolean>();
  const [accessError, setAccessError] = React.useState('');
  const checkAccess = React.useCallback(async (): Promise<void> => {
    setAccessError('');
    try {
      const [agentTeams, adminStatus] = await Promise.all([
        props.ticketService.getAgentTeams(),
        props.ticketService.isAdminUser()
      ]);
      setAgent(agentTeams.length > 0);
      setIsAdmin(adminStatus);
    }
    catch {
      setAgent(false);
      setIsAdmin(false);
      setAccessError('Could not check support-team membership. Your request form remains available.');
    }
  }, [props.ticketService]);
  React.useEffect(() => { checkAccess().catch(() => undefined); }, [checkAccess]);

  const sitePagesMatch = window.location.pathname.match(/^(.*\/SitePages\/)/i);
  const basePagePath = sitePagesMatch ? sitePagesMatch[1] : `${window.location.pathname.replace(/\/+$/, '')}/SitePages/`;
  const operationsUrl = `${basePagePath}Operations.aspx`;

  // Preserve Power Automate deep links (ServiceDesk.aspx?view=queue&ticket=123 or ?view=admin) by routing verified staff to Operations.aspx
  React.useEffect(() => {
    if ((initialView === 'queue' || initialView === 'admin') && (agent === true || isAdmin === true)) {
      const params = new URLSearchParams();
      params.set('view', initialView === 'admin' ? 'admin' : 'workbench');
      if (queueTicketId) params.set('ticket', String(queueTicketId));
      window.location.replace(`${operationsUrl}?${params.toString()}`);
    }
  }, [initialView, agent, isAdmin, queueTicketId, operationsUrl]);

  if (initialView === 'rfc-review') return <RfcDecisionReview service={props.ticketService} email={props.currentUserEmail || ''} />;
  const selected = sections[section];
  const staffAccess = agent === true || isAdmin === true;

  return (
    <ThemeProvider theme={createExampleOrgFluentTheme('holdings', 'portal')}><section style={getExampleOrgCssVariables('holdings', 'portal')} className={styles.serviceDesk} aria-label="ExampleOrg service desk">
      <AppShellHeader
        workspaceTitle="Employee Self-Service Portal"
        tabs={[
          { key: 'home', label: 'Home' },
          { key: 'overview', label: 'Raise a Request' },
          { key: 'requests', label: 'My Tickets' },
          { key: 'approvals', label: 'My Approvals' },
          { key: 'solutions', label: 'Solutions' }
        ]}
        activeTab={section}
        onSelectTab={(key: string) => {
          setSection(key as Section);
          if (key !== 'requests') { setRequestId(undefined); setInitialStatusFilter(undefined); }
          if (key === 'overview') { setCatalogMode('all'); setInitialCategoryCode(undefined); }
          setQueueTicketId(undefined);
        }}
        primaryAction={{
          label: 'New Request',
          onClick: () => {
            setCatalogMode('all');
            setInitialCategoryCode(undefined);
            setSection('overview');
            setRequestId(undefined);
            setQueueTicketId(undefined);
          }
        }}
        switcher={staffAccess ? { label: 'Agent Console', href: operationsUrl, direction: 'toOps' } : undefined}
        userDisplayName={props.userDisplayName}
      />

      {section === 'home' && (
        <PortalHome
          service={props.ticketService}
          userDisplayName={props.userDisplayName}
          onReportIssue={cat => {
            setCatalogMode('incident');
            setInitialCategoryCode(cat);
            setSection('overview');
          }}
          onRequestService={cat => {
            setCatalogMode('service');
            setInitialCategoryCode(cat);
            setSection('overview');
          }}
          onViewSolutions={articleId => {
            setSelectedSolutionId(articleId);
            setSection('solutions');
          }}
          onViewRequests={(statusFilter, id) => {
            setInitialStatusFilter(statusFilter);
            setRequestId(id);
            setSection('requests');
          }}
          onViewApprovals={() => setSection('approvals')}
        />
      )}

      <div className={styles.portalBody} hidden={section === 'home'}>
        {accessError && <MessageBar messageBarType={MessageBarType.error}>{accessError} <DefaultButton text="Retry access check" onClick={() => { checkAccess().catch(() => undefined); }} /></MessageBar>}
        {queueTicketId && agent === false && isAdmin === false && <MessageBar messageBarType={MessageBarType.warning}>Your account cannot open this team queue.</MessageBar>}
        <div className={styles.content} role="region" aria-label={selected.title}>
          <div className={styles.portalSubheader}>
            <div>
              <h2>{selected.title}</h2>
              <p className={styles.message}>{selected.description}</p>
            </div>
          </div>
          <div hidden={section !== 'overview'}>
            <ErrorBoundary fallbackMessage="The intake form encountered an issue.">
              <RequestIntake
                service={props.ticketService}
                currentUserEmail={props.currentUserEmail}
                userDisplayName={props.userDisplayName}
                catalogMode={catalogMode}
                initialCategoryCode={initialCategoryCode}
                onChangeCatalogMode={setCatalogMode}
                onSubmitted={() => setRevision(v => v + 1)}
                onViewRequest={id => { setRequestId(id); setSection('requests'); }}
              />
            </ErrorBoundary>
          </div>
          <div hidden={section !== 'approvals'}><MyApprovals service={props.ticketService} currentUserEmail={props.currentUserEmail} /></div>
          {(section === 'requests' || requestsOpened) && <div hidden={section !== 'requests'}><MyRequests service={props.ticketService} revision={revision} requestId={requestId} initialStatusFilter={initialStatusFilter} /></div>}
          {section === 'solutions' && <SolutionsView initialArticleId={selectedSolutionId} onReportIssue={() => { setCatalogMode('incident'); setInitialCategoryCode(undefined); setSection('overview'); }} />}
        </div>
        <footer className={styles.footer}>ExampleOrg Holdings IT Service Desk · Authorized Personnel Only · All activity is monitored and audited.</footer>
      </div>
    </section></ThemeProvider>
  );
}
