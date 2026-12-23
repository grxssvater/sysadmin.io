import * as React from 'react';
import { DefaultButton, Icon, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import { MaintenanceWindow, OperationsCalendarData, TicketService } from '../../serviceDesk/domain/tickets';
import styles from './ServiceDeskOperations.module.scss';

export interface MaintenanceCalendarProps {
  service: TicketService;
}

export default function MaintenanceCalendar({ service }: MaintenanceCalendarProps): React.ReactElement {
  const [data, setData] = React.useState<OperationsCalendarData>();
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState('');
  const [categoryFilter, setCategoryFilter] = React.useState<string>('All');

  const load = React.useCallback(async (): Promise<void> => {
    setLoading(true);
    setError('');
    try {
      const result = await service.getOperationsCalendar();
      setData(result);
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Could not load operational calendar.');
    } finally {
      setLoading(false);
    }
  }, [service]);

  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  if (loading && !data) {
    return (
      <div style={{ padding: '32px 0', textAlign: 'center' }}>
        <Spinner size={SpinnerSize.large} label="Loading maintenance windows and operational schedule…" />
      </div>
    );
  }

  const events = data?.events || [];
  const filteredEvents = categoryFilter === 'All'
    ? events
    : events.filter(e => e.category === categoryFilter || (categoryFilter === 'Active' && e.status === 'Active'));

  const getBorderClass = (cat: MaintenanceWindow['category']): string => {
    switch (cat) {
      case 'Freeze': return styles.freeze;
      case 'Maintenance': return styles.maintenance;
      case 'Deployment': return styles.deployment;
      case 'Outage': return styles.outage;
      default: return '';
    }
  };

  return (
    <div className={styles.calendarLayout} role="region" aria-label="Maintenance Calendar and Operations Schedule">
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      {/* 1. Operating Window & SLA Policies */}
      <div className={styles.holidayContainer} style={{ marginTop: 0 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', flexWrap: 'wrap', gap: 12 }}>
          <div>
            <h4 style={{ margin: '0 0 6px', color: 'var(--desk-primary, #003893)' }}>
              Operating Window &amp; SLA Response Window
            </h4>
            <p className={styles.introduction}>
              Lagos timezone operating parameters, working calendar, and automatic ticket resolution timeline.
            </p>
          </div>
          <DefaultButton
            text="Refresh Schedule"
            iconProps={{ iconName: 'Refresh' }}
            disabled={loading}
            onClick={() => { load().catch(() => undefined); }}
          />
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: 16, marginTop: 14 }}>
          <div>
            <span style={{ fontSize: 11, fontWeight: 700, textTransform: 'uppercase', color: 'var(--desk-secondary, #605e5c)' }}>
              Operating Window
            </span>
            <p style={{ margin: '4px 0 0', fontWeight: 600 }}>{data?.policy.operatingHours || 'Africa/Lagos (UTC+1) 08:00 - 17:00 WAT'}</p>
          </div>
          <div>
            <span style={{ fontSize: 11, fontWeight: 700, textTransform: 'uppercase', color: 'var(--desk-secondary, #605e5c)' }}>
              Business Working Days
            </span>
            <p style={{ margin: '4px 0 0', fontWeight: 600 }}>Monday through Friday</p>
          </div>
          <div>
            <span style={{ fontSize: 11, fontWeight: 700, textTransform: 'uppercase', color: 'var(--desk-secondary, #605e5c)' }}>
              Auto-Closure QA Window
            </span>
            <p style={{ margin: '4px 0 0', fontWeight: 600 }}>{data?.policy.responseDays || 5} Business Days after Resolution</p>
          </div>
          <div>
            <span style={{ fontSize: 11, fontWeight: 700, textTransform: 'uppercase', color: 'var(--desk-secondary, #605e5c)' }}>
              Automated Sweeper Engine
            </span>
            <p style={{ margin: '4px 0 0', fontWeight: 600, color: '#107c41' }}>
              <Icon iconName="CompletedSolid" style={{ marginRight: 6 }} /> Active (SD Calendar Cursor)
            </p>
          </div>
        </div>
      </div>

      {/* 2. Scheduled Maintenance Windows & Change Freezes */}
      <div>
        <div className={styles.calendarHeader}>
          <div>
            <h4>Scheduled Maintenance &amp; Change Freezes ({filteredEvents.length})</h4>
            <p className={styles.introduction}>
              Planned change freezes, infrastructure patching, and platform updates observed by operations.
            </p>
          </div>

          {/* Filter Pills */}
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            {['All', 'Active', 'Freeze', 'Maintenance', 'Deployment'].map(cat => (
              <DefaultButton
                key={cat}
                text={cat}
                styles={{
                  root: {
                    borderRadius: 999,
                    height: 28,
                    padding: '0 12px',
                    backgroundColor: categoryFilter === cat ? 'var(--desk-primary, #003893)' : undefined,
                    color: categoryFilter === cat ? '#ffffff' : undefined,
                    borderColor: categoryFilter === cat ? 'var(--desk-primary, #003893)' : undefined
                  }
                }}
                onClick={() => setCategoryFilter(cat)}
              />
            ))}
          </div>
        </div>

        {filteredEvents.length === 0 ? (
          <p className={styles.introduction}>No maintenance windows found for the selected category.</p>
        ) : (
          <div className={styles.eventCardList}>
            {filteredEvents.map(evt => (
              <div key={evt.id} className={`${styles.eventCard} ${getBorderClass(evt.category)}`}>
                <div className={styles.eventTopRow}>
                  <strong>{evt.title}</strong>
                  <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
                    <span className={`${styles.badgePill} ${evt.category === 'Freeze' ? styles.badgeWarning : styles.badgeInfo}`}>
                      {evt.category}
                    </span>
                    <span className={`${styles.badgePill} ${evt.status === 'Active' ? styles.badgeSuccess : styles.badgeInfo}`}>
                      {evt.status}
                    </span>
                  </div>
                </div>

                <div className={styles.eventMeta}>
                  <span>
                    <Icon iconName="Clock" /> {evt.startDateTime} &rarr; {evt.endDateTime}
                  </span>
                  <span>
                    <Icon iconName="Devices3" /> Affected: <em>{evt.affectedSystems}</em>
                  </span>
                </div>

                <p className={styles.eventDesc}>{evt.description}</p>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* 3. Statutory Public Holidays (Nigeria) */}
      <div className={styles.holidayContainer}>
        <h4 style={{ margin: '0 0 6px', color: 'var(--desk-primary, #003893)' }}>
          Statutory Bank &amp; Public Holiday Calendar (Nigeria)
        </h4>
        <p className={styles.introduction}>
          Official statutory non-working days observed by ExampleOrg. Standard P3 resolution timers and the 5-day auto-closure QA window pause on these dates.
        </p>

        <div className={styles.holidayChips}>
          {data?.policy.holidays.map((h, i) => (
            <span key={i} className={styles.holidayChip}>
              <Icon iconName="Calendar" style={{ color: 'var(--desk-accent, #f05a00)' }} /> {h}
            </span>
          ))}
        </div>
      </div>
    </div>
  );
}
