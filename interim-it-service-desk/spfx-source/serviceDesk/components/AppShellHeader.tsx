import * as React from 'react';
import styles from './AppShellHeader.module.scss';

export interface AppShellTab {
  key: string;
  label: string;
  badge?: number | string;
  href?: string;
}

export interface AppShellHeaderProps {
  workspaceTitle: string;
  tabs: AppShellTab[];
  activeTab: string;
  onSelectTab: (key: string) => void;
  primaryAction?: {
    label: string;
    onClick: () => void;
  };
  switcher?: {
    label: string;
    href: string;
    direction: 'toOps' | 'toPortal';
  };
  secondaryLink?: {
    label: string;
    href: string;
  };
  onRefresh?: () => void;
  refreshing?: boolean;
  userDisplayName?: string;
}

/**
 * Shared dark-slate corporate ITSM top navigation bar for both the Employee Portal and Operations Console.
 */
export default function AppShellHeader(props: AppShellHeaderProps): React.ReactElement {
  return (
    <header className={styles.appShellBar} role="banner">
      <div className={styles.leftGroup}>
        <div className={styles.brandBlock}>
          <div className={styles.brandMark}>
            <span>IT Service Desk</span>
          </div>
          <div className={styles.brandText}>
            <span className={styles.brandTitle}>ExampleOrg Service Desk</span>
            <span className={styles.brandSubtitle}>{props.workspaceTitle}</span>
          </div>
        </div>

        <nav className={styles.navTabs} aria-label={`${props.workspaceTitle} navigation`}>
          {props.tabs.map(tab => {
            const isActive = tab.key === props.activeTab;
            if (tab.href) {
              return (
                <a
                  key={tab.key}
                  href={tab.href}
                  className={`${styles.navTab} ${isActive ? styles.navTabActive : ''}`}
                  aria-current={isActive ? 'page' : undefined}
                >
                  <span>{tab.label}</span>
                  {tab.badge !== undefined && <span className={styles.tabBadge}>{tab.badge}</span>}
                </a>
              );
            }
            return (
              <button
                key={tab.key}
                type="button"
                className={`${styles.navTab} ${isActive ? styles.navTabActive : ''}`}
                aria-current={isActive ? 'page' : undefined}
                onClick={() => props.onSelectTab(tab.key)}
              >
                <span>{tab.label}</span>
                {tab.badge !== undefined && <span className={styles.tabBadge}>{tab.badge}</span>}
              </button>
            );
          })}
        </nav>
      </div>

      <div className={styles.rightGroup}>
        {props.onRefresh && (
          <button
            type="button"
            className={styles.utilityBtn}
            onClick={props.onRefresh}
            disabled={props.refreshing}
            title="Refresh live telemetry and queue state"
          >
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" aria-hidden="true">
              <path d="M23 4v6h-6M1 20v-6h6" />
              <path d="M3.51 9a9 9 0 0114.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0020.49 15" />
            </svg>
            <span>{props.refreshing ? 'Refreshing…' : 'Refresh'}</span>
          </button>
        )}

        {props.primaryAction && (
          <button type="button" className={styles.primaryCta} onClick={props.primaryAction.onClick}>
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" aria-hidden="true">
              <path d="M12 5v14M5 12h14" />
            </svg>
            <span>{props.primaryAction.label}</span>
          </button>
        )}

        {props.secondaryLink && (
          <a href={props.secondaryLink.href} className={styles.utilityBtn}>
            <span>{props.secondaryLink.label}</span>
          </a>
        )}

        {props.switcher && (
          <a href={props.switcher.href} className={styles.utilityBtn}>
            {props.switcher.direction === 'toPortal' && (
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" aria-hidden="true">
                <path d="M15 19l-7-7 7-7" />
              </svg>
            )}
            <span>{props.switcher.label}</span>
            {props.switcher.direction === 'toOps' && (
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" aria-hidden="true">
                <path d="M9 5l7 7-7 7" />
              </svg>
            )}
          </a>
        )}

        {props.userDisplayName && (
          <span className={styles.userBadge} title={props.userDisplayName}>
            {props.userDisplayName}
          </span>
        )}
      </div>
    </header>
  );
}
