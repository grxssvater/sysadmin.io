import * as React from 'react';
import { DefaultButton, Icon, SearchBox } from '@fluentui/react';
import { Category } from '../domain/tickets';
import styles from './ServiceCatalogGrid.module.scss';

export interface ServiceCatalogMeta {
  title: string;
  description: string;
  iconName: string;
  badge?: string;
  keywords: string[];
}

export const CATALOG_METADATA: Record<string, ServiceCatalogMeta> = {
  HRONBOARDING: {
    title: 'HR Onboarding',
    description: 'Requisition new employee profiles, M365 & Zoho accounts, and physical work tools.',
    iconName: 'AddFriend',
    keywords: ['new hire', 'staff', 'employee', 'resumption', 'zoho', 'm365', 'laptop', 'equipment']
  },
  CHANGEREQUEST: {
    title: 'Change Request (RFC)',
    description: 'Submit Standard, Normal, Major, or Emergency changes across Cloud Infrastructure, DevOps, DevSecOps, Databases, and Applications.',
    iconName: 'Deploy',
    keywords: ['change', 'rfc', 'cab', 'cloud', 'infrastructure', 'huawei', 'mtn', 'onprem', 'fusioncube', 'aws', 'gcp', 'vm', 'database', 'cce', 'kubernetes', 'server', 'dba', 'devops', 'devsecops', 'deployment', 'release', 'hotfix', 'patch']
  },
  DATAHANDLING: {
    title: 'Production Data Handling',
    description: 'Authorisation for production data extraction, migration, copying, or test/dev use (CSTL-IT GOV-FRM v1.0).',
    iconName: 'Database',
    keywords: ['data', 'production', 'migration', 'copy', 'extract', 'dba', 'test', 'dev', 'database', 'governance', 'ciso', 'gcio', 'authorisation']
  },
  CLOUDPROVISIONING: {
    title: 'Cloud Provisioning & Infrastructure',
    description: 'Requisition Huawei Cloud, MTN Cloud, On-Premises HCI, AWS, or GCP compute VMs, managed databases, container clusters, and core infrastructure.',
    iconName: 'Cloud',
    badge: 'Self-Service',
    keywords: ['cloud', 'infrastructure', 'huawei', 'mtn', 'onprem', 'aws', 'gcp', 'vm', 'database', 'cce', 'kubernetes', 'server', 'hosting', 'dba', 'devops', 'devsecops']
  },
  CLOUDINFRA: {
    title: 'Cloud Infrastructure',
    description: 'Cloud VMs (ECS, EC2, FusionCube VM), Core Networking (VPC, Subnets, VPN), and Object Storage.',
    iconName: 'ServerProcesses',
    badge: 'Self-Service',
    keywords: ['cloud', 'infrastructure', 'vm', 'ecs', 'ec2', 'vpc', 'subnet', 'vpn', 'obs', 's3', 'storage']
  },
  DBA: {
    title: 'Database Administration (DBA)',
    description: 'Relational DBs (RDS MySQL, PostgreSQL, SQL Server), scaling, read replicas, and backup requests.',
    iconName: 'Database',
    badge: 'Self-Service',
    keywords: ['database', 'dba', 'rds', 'mysql', 'postgres', 'postgresql', 'sql', 'aurora', 'backup', 'replica']
  },
  DEVOPS: {
    title: 'DevOps & DevSecOps Platform',
    description: 'Container clusters (CCE, EKS, Kubernetes), CI/CD pipelines, container registries (SWR, ECR), and security.',
    iconName: 'TFVCLogo',
    badge: 'Self-Service',
    keywords: ['devops', 'devsecops', 'cce', 'eks', 'swr', 'ecr', 'pipeline', 'cicd', 'waf', 'security', 'firewall']
  },
  APPSUPPORT: {
    title: 'Product/Application Support',
    description: 'Internal product technical support for ExampleOrg, ExampleOrgPay, terminal POS, and custom platforms.',
    iconName: 'AppIconDefault',
    keywords: ['product', 'application', 'app', 'exampleorg', 'exampleorgpay', 'pos', 'terminal', 'bug', 'transaction', 'api', 'gateway']
  },
  HARDWARE: {
    title: 'Hardware & Work Tools',
    description: 'Procure new laptops, monitors, headsets, and peripherals, or report physical equipment faults.',
    iconName: 'Devices3',
    keywords: ['hardware', 'laptop', 'mouse', 'keyboard', 'monitor', 'headset', 'macbook', 'charger', 'repair', 'procurement']
  },
  ACCESS: {
    title: 'Access & Permissions',
    description: 'Request system accounts and elevated roles for Oracle NetSuite, SeaBas Core Banking, CRM, or Microsoft Entra ID.',
    iconName: 'Permissions',
    keywords: ['access', 'permission', 'erp', 'crm', 'netsuite', 'seabas', 'core banking', 'entra', 'microsoft entra', 'role', 'privilege', 'admin']
  },
  M365: {
    title: 'Microsoft 365 & Email',
    description: 'Report issues with Outlook email, Teams, SharePoint, OneDrive, or enterprise licences.',
    iconName: 'Mail',
    keywords: ['m365', 'email', 'outlook', 'teams', 'sharepoint', 'onedrive', 'mailbox', 'calendar', 'office']
  },
  NETWORK: {
    title: 'Network & Connectivity',
    description: 'Office Wi-Fi, LAN ethernet cables, branch bandwidth, and VPN connectivity issues.',
    iconName: 'WifiEthernet',
    keywords: ['network', 'wifi', 'internet', 'lan', 'cable', 'vpn', 'bandwidth', 'slow', 'disconnect', 'branch']
  },
  SOFTWARE: {
    title: 'Software Support',
    description: 'Software installation requests, commercial software licences, and desktop application troubleshooting.',
    iconName: 'Installation',
    keywords: ['software', 'install', 'licence', 'license', 'app', 'update', 'desktop', 'tool']
  },
  USERADMIN: {
    title: 'User Administration',
    description: 'Account unlocks, password resets, profile updates, and multi-factor authentication (MFA) setup.',
    iconName: 'Contact',
    keywords: ['user', 'password', 'reset', 'unlock', 'mfa', '2fa', 'account', 'profile']
  },
  GENERAL: {
    title: 'General IT Assistance',
    description: 'General IT enquiries, consultations, or assistance that does not fit a specific category above.',
    iconName: 'Help',
    keywords: ['general', 'help', 'other', 'support', 'inquiry', 'question']
  }
};

export interface IServiceCatalogGridProps {
  categories: Category[];
  onSelectCategory: (code: string) => void;
  currentUserEmail?: string;
  catalogMode?: 'all' | 'incident' | 'service';
  onChangeCatalogMode?: (mode: 'all' | 'incident' | 'service') => void;
}

const INTERNAL_ROUTING_CODES = new Set(['CLOUDPROVISIONING', 'CLOUDINFRA', 'DBA', 'DEVOPS', 'DEVSECOPS', 'COREFINTECH']);
const INCIDENT_CODES = new Set(['APPSUPPORT', 'M365', 'NETWORK']);
const SERVICE_CODES = new Set(['GENERAL', 'HARDWARE', 'SOFTWARE', 'ACCESS', 'USERADMIN', 'HRONBOARDING', 'CHANGEREQUEST', 'DATAHANDLING']);

export default function ServiceCatalogGrid(props: IServiceCatalogGridProps): React.ReactElement {
  const [searchQuery, setSearchQuery] = React.useState('');
  const mode = props.catalogMode || 'all';

  const catalogItems = React.useMemo(() => {
    return props.categories
      .filter(cat => !INTERNAL_ROUTING_CODES.has(cat.code))
      .filter(cat => mode === 'incident' ? INCIDENT_CODES.has(cat.code) : mode === 'service' ? SERVICE_CODES.has(cat.code) : true)
      .map(cat => {
      const meta = CATALOG_METADATA[cat.code] || {
        title: cat.title,
        description: `Submit a support request or inquiry for ${cat.title}.`,
        iconName: 'Help',
        keywords: [cat.title.toLowerCase()]
      };

      return {
        code: cat.code,
        title: meta.title,
        description: meta.description,
        iconName: meta.iconName,
        badge: meta.badge,
        keywords: meta.keywords
      };
    });
  }, [props.categories, mode]);

  const filteredItems = React.useMemo(() => {
    const q = searchQuery.toLowerCase().trim();
    if (!q) return catalogItems;

    return catalogItems.filter(item => {
      const matchTitle = item.title.toLowerCase().includes(q);
      const matchDesc = item.description.toLowerCase().includes(q);
      const matchKeywords = item.keywords.some(kw => kw.toLowerCase().includes(q));
      const matchCode = item.code.toLowerCase().includes(q);
      return matchTitle || matchDesc || matchKeywords || matchCode;
    });
  }, [catalogItems, searchQuery]);

  return (
    <div className={styles.catalogContainer} role="region" aria-label="IT Service Catalog">
      <div className={styles.searchBarWrapper}>
        <SearchBox
          className={styles.searchBox}
          placeholder="Search IT services (e.g. laptop, wifi, cloud, onboarding, erp)…"
          value={searchQuery}
          onChange={(_, val) => setSearchQuery(val || '')}
          onClear={() => setSearchQuery('')}
          ariaLabel="Search IT services and catalog"
        />
      </div>

      <div className={styles.sectionHeader}>
        <div>
          <h4>
            {mode === 'incident'
              ? 'Incident Catalog: Report an issue or outage'
              : mode === 'service'
              ? 'Service Catalog: Request a new service or resource'
              : 'Choose a service category to get started'}
          </h4>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          {props.onChangeCatalogMode && (
            <div style={{ display: 'inline-flex', gap: 4 }}>
              <DefaultButton text="All" checked={mode === 'all'} onClick={() => props.onChangeCatalogMode?.('all')} styles={{ root: { minWidth: 48, height: 26, fontSize: 12 } }} />
              <DefaultButton text="Incidents" checked={mode === 'incident'} onClick={() => props.onChangeCatalogMode?.('incident')} styles={{ root: { minWidth: 68, height: 26, fontSize: 12 } }} />
              <DefaultButton text="Services" checked={mode === 'service'} onClick={() => props.onChangeCatalogMode?.('service')} styles={{ root: { minWidth: 68, height: 26, fontSize: 12 } }} />
            </div>
          )}
          <span className={styles.catalogCount}>
            {filteredItems.length} {filteredItems.length === 1 ? 'service available' : 'services available'}
          </span>
        </div>
      </div>

      {filteredItems.length === 0 ? (
        <div className={styles.emptyResults}>
          <p>No service matched &ldquo;{searchQuery}&rdquo;. Try another search term or browse all offerings.</p>
          <DefaultButton text="Clear Search" onClick={() => setSearchQuery('')} />
        </div>
      ) : (
        <div className={styles.catalogGrid}>
          {filteredItems.map(item => (
            <div
              key={item.code}
              className={styles.catalogCard}
              role="button"
              tabIndex={0}
              aria-label={`Select ${item.title}: ${item.description}`}
              onClick={() => props.onSelectCategory(item.code)}
              onKeyDown={event => {
                if (event.key === 'Enter' || event.key === ' ') {
                  event.preventDefault();
                  props.onSelectCategory(item.code);
                }
              }}
            >
              <div className={styles.cardTop}>
                <div className={styles.iconContainer}>
                  <Icon iconName={item.iconName} />
                </div>
                {item.badge && (
                  <span className={styles.pilotBadge}>{item.badge}</span>
                )}
              </div>

              <div className={styles.cardBody}>
                <h5 className={styles.cardTitle}>{item.title}</h5>
                <p className={styles.cardDescription}>{item.description}</p>
              </div>

              <div className={styles.cardFooter}>
                <span className={styles.actionLabel}>
                  Start request <Icon iconName="ChevronRight" style={{ fontSize: 10 }} />
                </span>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
