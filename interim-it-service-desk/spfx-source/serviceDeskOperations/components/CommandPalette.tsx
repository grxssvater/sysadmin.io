import * as React from 'react';
import { Icon } from '@fluentui/react';
import { AgentTicket } from '../../serviceDesk/domain/tickets';
import { MetricFilterType } from './OperationsMetricsCards';
import styles from './ServiceDeskOperations.module.scss';
import deskStyles from '../../serviceDesk/components/ServiceDesk.module.scss';

export interface ICommandPaletteProps {
  isOpen: boolean;
  onDismiss: () => void;
  tickets: AgentTicket[];
  onSelectTicket: (ticketId: number) => void;
  onSelectMetricFilter?: (filter: MetricFilterType | 'mine') => void;
  onSelectTeam?: (teamId: number) => void;
  onExportCsv?: () => void;
}

interface ICommandItem {
  id: string;
  type: 'ticket' | 'filter' | 'team' | 'action';
  title: string;
  subtitle?: string;
  badge?: string;
  iconName: string;
  ticketId?: number;
  metricFilter?: MetricFilterType | 'mine';
  teamId?: number;
  action?: () => void;
}

export function filterCommands(
  query: string,
  tickets: AgentTicket[],
  onExportCsv?: () => void
): ICommandItem[] {
  const cleanQuery = (query || '').trim().toLowerCase();

  const standardCommands: ICommandItem[] = [
    {
      id: 'cmd-filter-unassigned',
      type: 'filter',
      title: 'Filter: Unassigned Queue',
      subtitle: 'Show all open tickets requiring agent triage',
      iconName: 'ContactHeart',
      metricFilter: 'unassigned'
    },
    {
      id: 'cmd-filter-mine',
      type: 'filter',
      title: 'Filter: My Assigned Tickets',
      subtitle: 'Show open tickets assigned to you',
      iconName: 'UserFollowed',
      metricFilter: 'mine'
    },
    {
      id: 'cmd-filter-urgent',
      type: 'filter',
      title: 'Filter: P1 / P2 Urgent Backlog',
      subtitle: 'Show critical and high priority incidents',
      iconName: 'Warning',
      metricFilter: 'highPriority'
    },
    {
      id: 'cmd-filter-sla',
      type: 'filter',
      title: 'Filter: SLA Risk & Escalations',
      subtitle: 'Show unassigned tickets past SLA window (>30m / >4h)',
      iconName: 'Clock',
      metricFilter: 'slaRisk'
    },
    {
      id: 'cmd-filter-all',
      type: 'filter',
      title: 'Filter: All Open Backlog',
      subtitle: 'Clear filters and show full open queue',
      iconName: 'ClearFilter',
      metricFilter: 'backlog'
    },
    {
      id: 'cmd-team-it',
      type: 'team',
      title: 'Switch Queue: IT Support',
      subtitle: 'Team 13 — Hardware, Network, M365, Access, HR & Cloud',
      iconName: 'Devices3',
      teamId: 13
    },
    {
      id: 'cmd-team-app',
      type: 'team',
      title: 'Switch Queue: Product/Application Support',
      subtitle: 'Team 21: SeaBas, ExampleOrg, ExampleOrgPay & Business Apps',
      iconName: 'AppIconDefault',
      teamId: 21
    }
  ];

  if (onExportCsv) {
    standardCommands.push({
      id: 'cmd-action-export',
      type: 'action',
      title: 'Action: Export Queue to CSV',
      subtitle: 'Download RFC 4180 compliant CSV export of visible tickets',
      iconName: 'ExcelDocument',
      action: onExportCsv
    });
  }

  // If query is empty, return standard commands plus the first 5 tickets
  if (!cleanQuery) {
    const topTickets: ICommandItem[] = (tickets || []).slice(0, 5).map(t => ({
      id: `ticket-${t.id}`,
      type: 'ticket',
      title: `${t.ticketNumber} · ${t.subject}`,
      subtitle: `Status: ${t.status} | Priority: ${t.priority} | Assignee: ${t.assignedToName || 'Unassigned'}`,
      badge: t.priority,
      iconName: 'DocumentSearch',
      ticketId: t.id
    }));
    return [...topTickets, ...standardCommands];
  }

  // Match tickets
  const matchedTickets: ICommandItem[] = (tickets || [])
    .filter(t => {
      const numMatch = (t.ticketNumber || '').toLowerCase().indexOf(cleanQuery) >= 0;
      const idMatch = String(t.id) === cleanQuery;
      const subMatch = (t.subject || '').toLowerCase().indexOf(cleanQuery) >= 0;
      const reqMatch = (t.requesterName || '').toLowerCase().indexOf(cleanQuery) >= 0;
      const onBehalfMatch = (t.onBehalfOf || '').toLowerCase().indexOf(cleanQuery) >= 0;
      return numMatch || idMatch || subMatch || reqMatch || onBehalfMatch;
    })
    .slice(0, 15)
    .map(t => ({
      id: `ticket-${t.id}`,
      type: 'ticket',
      title: `${t.ticketNumber} · ${t.subject}`,
      subtitle: `Status: ${t.status} | Priority: ${t.priority} | Assignee: ${t.assignedToName || 'Unassigned'}`,
      badge: t.priority,
      iconName: 'DocumentSearch',
      ticketId: t.id
    }));

  // Match commands
  const matchedCommands = standardCommands.filter(c =>
    c.title.toLowerCase().indexOf(cleanQuery) >= 0 || (c.subtitle && c.subtitle.toLowerCase().indexOf(cleanQuery) >= 0)
  );

  return [...matchedTickets, ...matchedCommands];
}

export default function CommandPalette({
  isOpen,
  onDismiss,
  tickets,
  onSelectTicket,
  onSelectMetricFilter,
  onSelectTeam,
  onExportCsv
}: ICommandPaletteProps): React.ReactElement {
  const [query, setQuery] = React.useState('');
  const [selectedIndex, setSelectedIndex] = React.useState(0);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const listRef = React.useRef<HTMLUListElement>(null);

  const items = React.useMemo(() => {
    return filterCommands(query, tickets, onExportCsv);
  }, [query, tickets, onExportCsv]);

  // Reset selected index when query changes or items change
  React.useEffect(() => {
    setSelectedIndex(0);
  }, [query]);

  // Focus input on open
  React.useEffect(() => {
    if (isOpen) {
      setQuery('');
      setSelectedIndex(0);
      setTimeout(() => {
        if (inputRef.current) inputRef.current.focus();
      }, 50);
    }
  }, [isOpen]);

  const executeItem = React.useCallback((item: ICommandItem) => {
    if (item.type === 'ticket' && item.ticketId !== undefined) {
      onSelectTicket(item.ticketId);
    } else if (item.type === 'filter' && item.metricFilter && onSelectMetricFilter) {
      onSelectMetricFilter(item.metricFilter);
    } else if (item.type === 'team' && item.teamId !== undefined && onSelectTeam) {
      onSelectTeam(item.teamId);
    } else if (item.type === 'action' && item.action) {
      item.action();
    }
    onDismiss();
  }, [onSelectTicket, onSelectMetricFilter, onSelectTeam, onDismiss]);

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>): void => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedIndex(prev => (prev + 1) % (items.length || 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedIndex(prev => (prev - 1 + (items.length || 1)) % (items.length || 1));
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (items[selectedIndex]) {
        executeItem(items[selectedIndex]);
      }
    } else if (e.key === 'Escape') {
      e.preventDefault();
      onDismiss();
    }
  };

  if (!isOpen) return <React.Fragment />;

  return (
    <div
      className={styles.paletteBackdrop}
      onClick={onDismiss}
      role="dialog"
      aria-modal="true"
      aria-label="Operations command palette"
    >
      <div
        className={styles.paletteContainer}
        onClick={e => e.stopPropagation()}
      >
        <div className={styles.paletteSearchRow}>
          <Icon iconName="Search" className={styles.paletteSearchIcon} />
          <input
            ref={inputRef}
            type="text"
            className={styles.paletteInput}
            placeholder="Type a ticket number (e.g. 42), keyword, or command…"
            value={query}
            onChange={e => setQuery(e.target.value)}
            onKeyDown={handleKeyDown}
            aria-autocomplete="list"
            aria-controls="command-palette-results"
            aria-activedescendant={items[selectedIndex] ? items[selectedIndex].id : undefined}
          />
          <span className={styles.paletteEscBadge}>ESC</span>
        </div>

        <ul
          id="command-palette-results"
          ref={listRef}
          className={styles.paletteList}
          role="listbox"
        >
          {items.length === 0 ? (
            <li className={styles.paletteEmpty}>No matching tickets or commands found.</li>
          ) : (
            items.map((item, idx) => {
              const isSelected = idx === selectedIndex;
              return (
                <li
                  key={item.id}
                  id={item.id}
                  role="option"
                  aria-selected={isSelected}
                  className={`${styles.paletteItem} ${isSelected ? styles.paletteItemSelected : ''}`}
                  onClick={() => executeItem(item)}
                  onMouseEnter={() => setSelectedIndex(idx)}
                >
                  <div className={styles.paletteItemIconWrap}>
                    <Icon iconName={item.iconName} />
                  </div>
                  <div className={styles.paletteItemContent}>
                    <div className={styles.paletteItemTitleRow}>
                      <span className={styles.paletteItemTitle}>{item.title}</span>
                      {item.badge && (
                        <span className={`${deskStyles.priorityBadge} ${styles.palettePriorityBadge}`}>
                          {item.badge}
                        </span>
                      )}
                    </div>
                    {item.subtitle && (
                      <span className={styles.paletteItemSubtitle}>{item.subtitle}</span>
                    )}
                  </div>
                  {isSelected && (
                    <span className={styles.paletteEnterHint}>↵ Enter</span>
                  )}
                </li>
              );
            })
          )}
        </ul>

        <div className={styles.paletteFooter}>
          <span><strong>↑↓</strong> Navigate</span>
          <span><strong>↵</strong> Select</span>
          <span><strong>ESC</strong> Close</span>
          <span className={styles.paletteFooterCount}>{items.length} result{items.length === 1 ? '' : 's'}</span>
        </div>
      </div>
    </div>
  );
}
