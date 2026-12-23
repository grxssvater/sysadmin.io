import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType } from '@fluentui/react';
import { SPHttpClient } from '@microsoft/sp-http';
import styles from './InstitutionalMemoryDashboard.module.scss';
import { IInstitutionalMemoryDashboardProps } from './IInstitutionalMemoryDashboardProps';
import { IRow, loadDashboardRows } from '../services/dashboardData';

export default function InstitutionalMemoryDashboard(props: IInstitutionalMemoryDashboardProps): React.ReactElement<IInstitutionalMemoryDashboardProps> {
  const [rows, setRows] = React.useState<IRow[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [hasLoaded, setHasLoaded] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>();

  const load = React.useCallback(async (): Promise<void> => {
    setLoading(true); setError(undefined);
    try {
      const nextRows = await loadDashboardRows(props.webUrl, props.configurationListTitle,
        url => props.spHttpClient.get(url, SPHttpClient.configurations.v1));
      setRows(nextRows);
    } catch (loadError) {
      setError(loadError instanceof Error ? loadError.message : 'The dashboard data could not be loaded.');
    } finally { setLoading(false); setHasLoaded(true); }
  }, [props.spHttpClient, props.configurationListTitle, props.webUrl]);

  React.useEffect(() => { load().catch(() => undefined); }, [load]);
  const sum = (selector: (row: IRow) => number): number => rows.reduce((total, row) => total + selector(row), 0);
  const weekly = sum(row => row.libraryWeek + row.intakeWeek);
  const daily = sum(row => row.libraryToday + row.intakeToday);

  const initialLoading = loading && !hasLoaded;

  return <section className={styles.dashboard} aria-label="Institutional Memory governance dashboard">
    <div className={styles.header}><div><h2 className={styles.title}>Institutional Memory dashboard</h2><p className={styles.subtitle}>Upload activity across the current subsidiary reporting configuration.</p></div><div className={styles.actions}><span className={styles.status} role="status" aria-live="polite">{loading && hasLoaded ? 'Refreshing activity…' : error ? 'Activity could not be refreshed' : hasLoaded ? 'Activity is current' : 'Loading activity…'}</span><DefaultButton className={styles.refresh} text={loading && hasLoaded ? 'Refreshing' : 'Refresh'} onClick={() => load().catch(() => undefined)} disabled={loading} /></div></div>
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    {initialLoading ? <LoadingState /> : rows.length === 0 ? error ? null : <EmptyState /> : <>
      <div className={styles.cards}><Metric label="Uploads today" value={daily} emphasis="primary" /><Metric label="Uploads in the last 7 days" value={weekly} /><Metric label="Subsidiaries configured" value={rows.length} /></div>
      <div className={styles.tableWrap}><table className={styles.table}><caption className={styles.srOnly}>Institutional Memory activity by subsidiary. Counts use West Africa Time.</caption><thead><tr><th scope="col">Subsidiary</th><th scope="col" className={styles.number}>Library today</th><th scope="col" className={styles.number}>Intake today</th><th scope="col" className={styles.number}>Library (7 days)</th><th scope="col" className={styles.number}>Intake (7 days)</th><th scope="col" className={styles.number}>Files currently held</th></tr></thead><tbody>{rows.map(row => <tr key={row.name}><th scope="row">{row.name}</th><td className={styles.number}>{row.libraryToday}</td><td className={styles.number}>{row.intakeToday}</td><td className={styles.number}>{row.libraryWeek}</td><td className={styles.number}>{row.intakeWeek}</td><td className={styles.number}>{row.allFiles}</td></tr>)}</tbody></table></div>
    </>}
  </section>;
}

function Metric(props: { label: string; value: number; emphasis?: 'primary' }): React.ReactElement { return <div className={`${styles.card} ${props.emphasis === 'primary' ? styles.cardPrimary : ''}`}><div className={styles.cardLabel}>{props.label}</div><div className={styles.cardValue}>{props.value}</div></div>; }

function LoadingState(): React.ReactElement {
  return <div aria-label="Loading dashboard activity" aria-busy="true"><div className={styles.cards}><div className={`${styles.skeleton} ${styles.skeletonPrimary}`} /><div className={styles.skeleton} /><div className={styles.skeleton} /></div><div className={styles.tableSkeleton}>{Array.from({ length: 7 }, (_, index) => <div className={styles.skeletonRow} key={index} />)}</div></div>;
}

function EmptyState(): React.ReactElement {
  return <div className={styles.empty} role="status"><h3>No subsidiaries are enabled for reporting yet</h3><p>Ask a site owner to enable a completed subsidiary reporting record to include it in the dashboard and automated reports.</p></div>;
}
