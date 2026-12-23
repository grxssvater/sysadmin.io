import * as React from 'react';
import { Icon } from '@fluentui/react';
import { ApprovalItem, Category, RequestSummary, TicketService } from '../domain/tickets';
import { DEFLECTION_KNOWLEDGE_BASE, IDeflectionItem } from '../domain/ticketDeflection';
import styles from './ServiceDesk.module.scss';

export interface PortalHomeProps {
  service: TicketService;
  userDisplayName?: string;
  onReportIssue: (categoryCode?: string) => void;
  onRequestService: (categoryCode?: string) => void;
  onViewSolutions: (articleId?: string) => void;
  onViewRequests: (statusFilter?: string, ticketId?: number) => void;
  onViewApprovals: () => void;
}

interface MaintenanceAnnouncement {
  id: string;
  title: string;
  windowLabel: string;
  priority?: string;
}

export default function PortalHome({
  service,
  userDisplayName,
  onReportIssue,
  onRequestService,
  onViewSolutions,
  onViewRequests,
  onViewApprovals
}: PortalHomeProps): React.ReactElement {
  const [searchQuery, setSearchQuery] = React.useState('');
  const [solutionSearch, setSolutionSearch] = React.useState('');
  const [requests, setRequests] = React.useState<RequestSummary[]>([]);
  const [approvals, setApprovals] = React.useState<ApprovalItem[]>([]);
  const [categories, setCategories] = React.useState<Category[]>([]);
  const [announcements, setAnnouncements] = React.useState<MaintenanceAnnouncement[]>([]);

  React.useEffect(() => {
    service.getMyRequests?.().then(setRequests).catch(() => undefined);
    service.getApprovals?.('pending', 10).then(setApprovals).catch(() => undefined);
    service.getCategories?.().then(setCategories).catch(() => undefined);
    service.getOperationsCalendar?.().then(cal => {
      const items = (cal?.events || [])
        .filter(ev => ev.status !== 'Completed')
        .slice(0, 3)
        .map(ev => {
          const raw = ev.startDateTime || '';
          const parsed = raw ? new Date(raw) : null;
          const windowLabel = (parsed && !isNaN(parsed.getTime()))
            ? parsed.toLocaleDateString('en-NG', { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' })
            : (raw || 'Scheduled');
          return { id: String(ev.id), title: ev.title, windowLabel, priority: ev.category };
        });
      setAnnouncements(items);
    }).catch(() => undefined);
  }, [service]);

  const trimmedQuery = searchQuery.trim().toLowerCase();
  const matchedCategories = React.useMemo(() => {
    if (!trimmedQuery) return [];
    return categories
      .filter(c => `${c.title} ${c.code}`.toLowerCase().includes(trimmedQuery))
      .slice(0, 4);
  }, [categories, trimmedQuery]);

  const matchedSolutions = React.useMemo(() => {
    if (!trimmedQuery) return [];
    return DEFLECTION_KNOWLEDGE_BASE
      .filter(k => `${k.title} ${k.category} ${k.summary} ${k.keywords.join(' ')}`.toLowerCase().includes(trimmedQuery))
      .slice(0, 4);
  }, [trimmedQuery]);

  const filteredSolutionsWidget = React.useMemo(() => {
    const q = solutionSearch.trim().toLowerCase();
    if (!q) return DEFLECTION_KNOWLEDGE_BASE.slice(0, 4);
    return DEFLECTION_KNOWLEDGE_BASE
      .filter(k => `${k.title} ${k.category} ${k.summary}`.toLowerCase().includes(q))
      .slice(0, 4);
  }, [solutionSearch]);

  const pendingApprovalCount = requests.filter(r => r.status === 'Pending Approval').length;
  const openQueueCount = requests.filter(r => r.status === 'New' || r.status === 'Assigned' || r.status === 'Received - routing pending').length;
  const inProgressCount = requests.filter(r => r.status === 'In Progress').length;
  const resolvedCount = requests.filter(r => r.status === 'Resolved').length;

  return (
    <div className={styles.portalHomeWrap}>
      {/* Full-Width ManageEngine-Style Hero Banner */}
      <div className={styles.portalHeroBanner}>
        <div className={styles.portalHeroInner}>
          <h1>{userDisplayName ? `How can we help you, ${userDisplayName}?` : 'How can we help you?'}</h1>
          <div className={styles.portalHeroSearchWrap}>
            <div className={styles.portalHeroSearchBox}>
              <Icon iconName="Search" className={styles.portalHeroSearchIcon} />
              <input
                type="text"
                aria-label="Search service templates or solutions"
                placeholder="Search templates, IT services, or troubleshooting solutions..."
                value={searchQuery}
                onChange={e => setSearchQuery(e.target.value)}
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => setSearchQuery('')}
                  className={styles.portalHeroSearchClear}
                  aria-label="Clear search"
                >
                  Clear
                </button>
              )}
            </div>

            {(matchedCategories.length > 0 || matchedSolutions.length > 0) && (
              <div className={styles.portalHeroDropdown} role="listbox" aria-label="Search results">
                {matchedCategories.map(cat => (
                  <button
                    key={cat.code}
                    type="button"
                    className={styles.portalHeroResultRow}
                    onClick={() => onRequestService(cat.code)}
                  >
                    <span className={styles.portalHeroResultType}>Category</span>
                    <strong>{cat.title}</strong>
                  </button>
                ))}
                {matchedSolutions.map((sol: IDeflectionItem) => (
                  <button
                    key={sol.id}
                    type="button"
                    className={styles.portalHeroResultRow}
                    onClick={() => onViewSolutions(sol.id)}
                  >
                    <span className={styles.portalHeroResultTypeKb}>Solution</span>
                    <strong>{sol.title}</strong>
                  </button>
                ))}
              </div>
            )}
          </div>

          {/* 3 Primary Action Cards */}
          <div className={styles.portalHeroCards}>
            <button type="button" className={styles.portalHeroActionCard} onClick={() => onReportIssue()}>
              <div className={`${styles.heroActionIcon} ${styles.heroIconIssue}`}>
                <Icon iconName="IncidentTriangle" />
              </div>
              <div className={styles.heroActionText}>
                <h3>I am facing an Issue</h3>
                <span className={`${styles.heroActionBtn} ${styles.heroBtnIssue}`}>Report an Issue</span>
              </div>
            </button>

            <button type="button" className={styles.portalHeroActionCard} onClick={() => onRequestService()}>
              <div className={`${styles.heroActionIcon} ${styles.heroIconService}`}>
                <Icon iconName="AddToShoppingList" />
              </div>
              <div className={styles.heroActionText}>
                <h3>I need a new Service</h3>
                <span className={`${styles.heroActionBtn} ${styles.heroBtnService}`}>Request a Service</span>
              </div>
            </button>

            <button type="button" className={styles.portalHeroActionCard} onClick={() => onViewSolutions()}>
              <div className={`${styles.heroActionIcon} ${styles.heroIconSolution}`}>
                <Icon iconName="Lightbulb" />
              </div>
              <div className={styles.heroActionText}>
                <h3>I am looking for a Solution</h3>
                <span className={`${styles.heroActionBtn} ${styles.heroBtnSolution}`}>View Solutions</span>
              </div>
            </button>
          </div>
        </div>
      </div>

      {/* 4-Column ManageEngine Dashboard Widget Strip */}
      <div className={styles.portalWidgetsGrid}>
        {/* Widget 1: My Request Summary */}
        <section className={styles.portalWidgetCard} aria-label="My Request Summary">
          <div className={styles.portalWidgetHeader}>
            <h4>My Request Summary</h4>
            <button type="button" className={styles.widgetMoreLink} onClick={() => onViewRequests()}>View all</button>
          </div>
          <div className={styles.portalWidgetBody}>
            <button type="button" className={styles.summaryCounterRow} onClick={() => onViewRequests('Pending Approval')}>
              <span>Awaiting Approval</span>
              <strong>{pendingApprovalCount}</strong>
            </button>
            <button type="button" className={styles.summaryCounterRow} onClick={() => onViewRequests('New')}>
              <span>Pending / Queued</span>
              <strong>{openQueueCount}</strong>
            </button>
            <button type="button" className={styles.summaryCounterRow} onClick={() => onViewRequests('In Progress')}>
              <span>In Progress</span>
              <strong>{inProgressCount}</strong>
            </button>
            <button type="button" className={styles.summaryCounterRow} onClick={() => onViewRequests('Resolved')}>
              <span>Resolved</span>
              <strong>{resolvedCount}</strong>
            </button>
          </div>
        </section>

        {/* Widget 2: Announcements */}
        <section className={styles.portalWidgetCard} aria-label="Announcements">
          <div className={styles.portalWidgetHeader}>
            <h4>Announcements</h4>
          </div>
          <div className={styles.portalWidgetBody}>
            {announcements.length === 0 ? (
              <p className={styles.widgetEmptyText}>No scheduled maintenance or active service outages reported.</p>
            ) : (
              announcements.map(ann => (
                <div key={ann.id} className={styles.announcementItem}>
                  <div className={styles.announcementTitle}>{ann.title}</div>
                  <div className={styles.announcementMeta}>
                    <span>{ann.windowLabel}</span>
                    {ann.priority && <span className={styles.announcementBadge}>{ann.priority}</span>}
                  </div>
                </div>
              ))
            )}
          </div>
        </section>

        {/* Widget 3: My Approvals */}
        <section className={styles.portalWidgetCard} aria-label="My Approvals">
          <div className={styles.portalWidgetHeader}>
            <h4>My Approvals ({approvals.length})</h4>
            <button type="button" className={styles.widgetMoreLink} onClick={onViewApprovals}>Review</button>
          </div>
          <div className={styles.portalWidgetBody}>
            {approvals.length === 0 ? (
              <p className={styles.widgetEmptyText}>You have no requests waiting for your approval.</p>
            ) : (
              approvals.slice(0, 3).map(app => (
                <button key={app.id} type="button" className={styles.approvalWidgetItem} onClick={onViewApprovals}>
                  <div className={styles.approvalWidgetRef}>{app.ticketNumber}</div>
                  <div className={styles.approvalWidgetSubj}>{app.subject}</div>
                </button>
              ))
            )}
          </div>
        </section>

        {/* Widget 4: Popular Solutions */}
        <section className={styles.portalWidgetCard} aria-label="Popular Solutions">
          <div className={styles.portalWidgetHeader}>
            <h4>Popular Solutions</h4>
            <button type="button" className={styles.widgetMoreLink} onClick={() => onViewSolutions()}>More</button>
          </div>
          <div className={styles.portalWidgetBody}>
            <input
              type="text"
              className={styles.widgetInlineSearch}
              aria-label="Search solutions"
              placeholder="Search Solution..."
              value={solutionSearch}
              onChange={e => setSolutionSearch(e.target.value)}
            />
            {filteredSolutionsWidget.map(sol => (
              <button key={sol.id} type="button" className={styles.solutionWidgetItem} onClick={() => onViewSolutions(sol.id)}>
                <div className={styles.solutionWidgetTitle}>{sol.title}</div>
                <div className={styles.solutionWidgetCat}>{sol.category}</div>
              </button>
            ))}
          </div>
        </section>
      </div>
    </div>
  );
}
