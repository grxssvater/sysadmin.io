import * as React from 'react';
import {
  HROnboardingDetails,
  parseHROnboardingFromDescription,
  onboardingTypeLabels,
  generateBulkEntraPowerShell,
  exportCohortRosterToCsv,
  CohortMember,
  getSubsidiaryDomain,
  generateCorporateEmail,
  ZOHO_DEFAULT_DOMAIN
} from '../domain/hrOnboarding';
import styles from './ServiceDesk.module.scss';

export interface IHROnboardingSummaryProps extends HROnboardingDetails {
  description?: string;
}

export default function HROnboardingSummary(props: IHROnboardingSummaryProps): React.ReactElement | undefined {
  const [copiedScript, setCopiedScript] = React.useState(false);

  const details = (props.employeeName || (props.cohortMembers && props.cohortMembers.length > 0))
    ? props
    : parseHROnboardingFromDescription(props.description || '');

  const isCohort = details.onboardingMode === 'Cohort' || (details.cohortMembers && details.cohortMembers.length > 0);

  if (!isCohort && !details.employeeName && !details.onboardingType) {
    return undefined;
  }

  const typeLabel = details.onboardingType
    ? onboardingTypeLabels[details.onboardingType] || details.onboardingType
    : undefined;

  const accounts: string[] = [];
  if (details.accountM365) accounts.push('Microsoft 365 (Email & Teams)');
  if (details.accountZoho) {
    const apps = details.accountZohoApps && details.accountZohoApps.length > 0
      ? ` (${details.accountZohoApps.join(', ')})`
      : '';
    accounts.push(`Zoho${apps}`);
  }

  // Handle Cohort Batch Display
  if (isCohort) {
    const members: CohortMember[] = details.cohortMembers || [];
    const cohortTitle = details.cohortName || 'Batch Requisition';

    const handleCopyPowerShell = (): void => {
      const script = generateBulkEntraPowerShell(cohortTitle, details.employeeDepartment || 'General', members);
      if (typeof navigator !== 'undefined' && navigator.clipboard) {
        navigator.clipboard.writeText(script).then(() => {
          setCopiedScript(true);
          setTimeout(() => setCopiedScript(false), 3000);
        }).catch(() => {
          // Fallback if clipboard API is blocked
        });
      }
    };

    const handleExportCsv = (): void => {
      const csv = exportCohortRosterToCsv(cohortTitle, members, details.employeeDepartment);
      if (typeof window !== 'undefined' && typeof document !== 'undefined') {
        const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        const cleanName = cohortTitle.toLowerCase().replace(/[^a-z0-9]/g, '-');
        link.download = `cohort-roster-${cleanName}.csv`;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
      }
    };

    return (
      <div className={styles.cohortSummaryContainer} aria-label="HR Cohort Onboarding Details">
        <div className={styles.cohortSummaryHeader}>
          <div className={styles.cohortHeaderBadge}>
            <span className={styles.cohortBadgeIcon}>👥</span>
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                <h4 className={styles.cohortSummaryTitle}>{cohortTitle}</h4>
                {details.cohortBatchId && (
                  <span style={{ fontSize: 11, padding: '2px 8px', borderRadius: 9999, background: '#e0e7ff', color: '#3730a3', fontWeight: 700 }}>
                    🔗 Batch: {details.cohortBatchId}
                  </span>
                )}
                {details.cohortPart && (
                  <span style={{ fontSize: 11, padding: '2px 8px', borderRadius: 9999, background: '#dcfce7', color: '#166534', fontWeight: 700 }}>
                    {details.cohortPart}
                  </span>
                )}
              </div>
              <p className={styles.cohortSummarySub}>
                Cohort Onboarding &bull; {members.length} {members.length === 1 ? 'Candidate' : 'Candidates'} &bull; {details.employeeSubsidiary ? `${details.employeeSubsidiary}, ` : ''}{details.employeeDepartment || 'Department'}
              </p>
            </div>
          </div>
          <div className={styles.cohortActionButtons}>
            <button
              type="button"
              className={styles.cohortBtnSecondary}
              onClick={handleExportCsv}
              title="Download CSV roster"
            >
              📥 Export CSV
            </button>
            <button
              type="button"
              className={`${styles.cohortBtnPrimary} ${copiedScript ? styles.cohortBtnSuccess : ''}`}
              onClick={handleCopyPowerShell}
              title="Generate Microsoft Graph PowerShell script for bulk user creation"
            >
              {copiedScript ? '✓ PowerShell Copied!' : '⚡ Copy Entra PowerShell'}
            </button>
          </div>
        </div>

        {/* Cohort Summary Metadata */}
        <div className={styles.cohortMetaGrid}>
          {details.employeeSubsidiary && (
            <div className={styles.cohortMetaItem}>
              <span className={styles.cohortMetaLabel}>Subsidiary Entity</span>
              <span className={styles.cohortMetaValue}>{details.employeeSubsidiary}</span>
            </div>
          )}
          {details.employeeDepartment && (
            <div className={styles.cohortMetaItem}>
              <span className={styles.cohortMetaLabel}>Department</span>
              <span className={styles.cohortMetaValue}>{details.employeeDepartment}</span>
            </div>
          )}
          <div className={styles.cohortMetaItem}>
            <span className={styles.cohortMetaLabel}>Total Candidates</span>
            <span className={styles.cohortMetaValue}>{members.length} {members.length === 1 ? 'Hire' : 'Hires'}</span>
          </div>
          {details.employeeManager && (
            <div className={styles.cohortMetaItem}>
              <span className={styles.cohortMetaLabel}>Partition Approver</span>
              <span className={styles.cohortMetaValue}>{details.employeeManager}</span>
            </div>
          )}
        </div>

        {/* Dense Roster Table */}
        <div className={styles.cohortTableWrapper}>
          <table className={styles.cohortRosterTable}>
            <thead>
              <tr>
                <th style={{ width: '36px' }}>#</th>
                <th>Full Legal Name</th>
                <th>Personal Email &amp; Phone</th>
                <th>Role &amp; Department</th>
                <th>Subsidiary &amp; Domain</th>
                <th>Assigned Email</th>
                <th>Scope &amp; Accounts</th>
                <th>Work Tools</th>
                <th>Line Manager</th>
                <th>Resumption Date</th>
                <th>Status</th>
              </tr>
            </thead>
            <tbody>
              {members.map((m, idx) => {
                const subDomain = m.corporateDomain || getSubsidiaryDomain(m.subsidiary || details.employeeSubsidiary);
                const assignedEmail = m.corporateEmail || generateCorporateEmail(m.name, subDomain);
                const zohoMail = m.zohoEmail || generateCorporateEmail(m.name, ZOHO_DEFAULT_DOMAIN);
                const type = m.onboardingType || 'Both';
                const accSys = m.accountType || 'M365';
                const isAccOnly = type === 'Account';
                const isWorkToolsOnly = type === 'WorkTools';

                return (
                  <tr key={m.id || String(idx)}>
                    <td style={{ fontWeight: 700, color: 'var(--desk-secondary, #556376)' }}>{idx + 1}</td>
                    <td style={{ fontWeight: 600 }}>{m.name}</td>
                    <td>
                      <a href={`mailto:${m.personalEmail}`} style={{ color: 'var(--desk-primary, #003893)', textDecoration: 'none', display: 'block' }}>
                        {m.personalEmail}
                      </a>
                      {m.phone && <span style={{ fontSize: 11, color: '#64748b' }}>{m.phone}</span>}
                    </td>
                    <td>
                      <div style={{ fontWeight: 600, color: '#1e293b' }}>{m.jobTitle}</div>
                      {m.department && <div style={{ fontSize: 11, color: '#64748b' }}>{m.department}</div>}
                    </td>
                    <td>
                      <span style={{ fontSize: 11, padding: '2px 6px', borderRadius: 4, background: '#f1f5f9', color: '#334155', fontWeight: 600, display: 'block' }}>
                        {m.subsidiary || details.employeeSubsidiary || 'ExampleOrg Holdings (HoldCo / Group)'}
                      </span>
                      <span style={{ fontSize: 11, color: '#003893', fontWeight: 600 }}>
                        {subDomain}
                      </span>
                    </td>
                    <td>
                      {!isWorkToolsOnly && (accSys === 'M365' || accSys === 'Both') && assignedEmail && (
                        <span style={{ fontSize: 12, fontWeight: 600, color: '#047857', display: 'block' }}>
                          M365: {assignedEmail}
                        </span>
                      )}
                      {!isWorkToolsOnly && (accSys === 'Zoho' || accSys === 'Both') && zohoMail && (
                        <span style={{ fontSize: 12, fontWeight: 600, color: '#b45309', display: 'block' }}>
                          Zoho: {zohoMail}
                        </span>
                      )}
                      {isWorkToolsOnly && (
                        <span style={{ fontSize: 11, color: '#94a3b8' }}>N/A (Work Tools Only)</span>
                      )}
                    </td>
                    <td>
                      <span style={{ fontSize: 11, padding: '2px 6px', borderRadius: 4, background: isAccOnly ? '#f0fdf4' : (isWorkToolsOnly ? '#fef3c7' : '#eff6ff'), color: isAccOnly ? '#166534' : (isWorkToolsOnly ? '#92400e' : '#1e40af'), fontWeight: 600, display: 'block' }}>
                        {type === 'Both' ? `Both (${accSys})` : (isAccOnly ? `Account (${accSys})` : 'Work Tools Only')}
                      </span>
                    </td>
                    <td>
                      <span className={styles.cohortDeviceTag}>
                        {isAccOnly ? 'None (Account Only)' : (m.deviceType || details.deviceType || 'Standard Windows Laptop')}
                      </span>
                    </td>
                    <td style={{ fontSize: 12 }}>
                      {m.managerEmail || details.employeeManager ? (
                        <a href={`mailto:${m.managerEmail || details.employeeManager}`} style={{ color: 'var(--desk-primary, #003893)', textDecoration: 'none' }}>
                          {m.managerEmail || details.employeeManager}
                        </a>
                      ) : (
                        <span style={{ color: '#94a3b8' }}>{isAccOnly ? 'Not Required' : 'None'}</span>
                      )}
                    </td>
                    <td style={{ fontSize: 12, color: '#334155' }}>
                      {m.startDate || details.employeeStartDate || 'TBD'}
                    </td>
                    <td>
                      <span className={m.status === 'Provisioned' ? styles.statusTagProvisioned : styles.statusTagPending}>
                        {m.status === 'Provisioned' ? '✓ Provisioned' : '● Pending'}
                      </span>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {details.additionalNotes && (
          <div className={styles.cohortNotesBlock}>
            <strong>Additional Requisition Notes:</strong>
            <p>{details.additionalNotes}</p>
          </div>
        )}
      </div>
    );
  }

  // Single Employee Display (Backwards compatible)
  const singleSubDomain = details.corporateDomain || getSubsidiaryDomain(details.employeeSubsidiary);
  const singleM365Email = details.corporateEmail || (details.employeeName ? generateCorporateEmail(details.employeeName, singleSubDomain) : undefined);
  const singleZohoEmail = details.zohoEmail || (details.employeeName ? generateCorporateEmail(details.employeeName, ZOHO_DEFAULT_DOMAIN) : undefined);

  return (
    <dl aria-label="HR onboarding details" className={styles.singleOnboardingDl}>
      {typeLabel && <><dt>Onboarding type</dt><dd>{typeLabel}</dd></>}
      {details.employeeName && <><dt>New employee</dt><dd>{details.employeeName}</dd></>}
      {details.employeePersonalEmail && <><dt>Personal email</dt><dd>{details.employeePersonalEmail}</dd></>}
      {details.employeePhone && <><dt>Phone</dt><dd>{details.employeePhone}</dd></>}
      {details.employeeJobTitle && <><dt>Designated role</dt><dd>{details.employeeJobTitle}</dd></>}
      {details.employeeSubsidiary && <><dt>Subsidiary entity</dt><dd>{details.employeeSubsidiary}</dd></>}
      {(details.accountM365 ?? true) && details.employeeSubsidiary && (
        <><dt>Primary domain</dt><dd><code>{singleSubDomain}</code></dd></>
      )}
      {(details.accountM365 ?? true) && singleM365Email && (
        <><dt>Assigned M365 email</dt><dd><strong style={{ color: '#047857' }}>{singleM365Email}</strong></dd></>
      )}
      {details.accountZoho && (
        <><dt>Assigned Zoho email</dt><dd><strong style={{ color: '#b45309' }}>{singleZohoEmail}</strong> (<code>{ZOHO_DEFAULT_DOMAIN}</code>)</dd></>
      )}
      {details.employeeDepartment && <><dt>Department</dt><dd>{details.employeeDepartment}</dd></>}
      {details.employeeStartDate && <><dt>Resumption date</dt><dd>{details.employeeStartDate}</dd></>}
      {details.employeeManager && <><dt>Line manager</dt><dd>{details.employeeManager}</dd></>}
      {accounts.length > 0 && <><dt>Account provisioning</dt><dd>{accounts.join('; ')}</dd></>}
      {details.deviceType && details.deviceType !== 'None' && <><dt>Work tools</dt><dd>{details.deviceType}</dd></>}
    </dl>
  );
}
