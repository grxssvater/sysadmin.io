import * as React from 'react';
import { ChoiceGroup, Checkbox, DefaultButton, DetailsList, Dropdown, Icon, MessageBar, MessageBarType, PrimaryButton, SelectionMode, Spinner, TextField } from '@fluentui/react';
import AppShellHeader from '../../serviceDesk/components/AppShellHeader';
import PeoplePickerField from '../../serviceDesk/components/PeoplePickerField';
import { DirectoryUser, TicketService } from '../../serviceDesk/domain/tickets';
import { AccessConfiguration, AccessRole, ExistingAccess, PermissionService } from '../services/PermissionService';
import styles from './PermissionsPanel.module.scss';

const roleNames = (row: ExistingAccess): string => [row.requester ? 'Requester' : '', row.teams.length ? 'Agent' : '',
  row.governance ? 'Governance and Administration' : '', row.siteAdmin ? 'Site collection administrator' : row.siteOwner ? 'Site owner' : '',
  row.legacyAdmin ? 'Legacy admin view' : ''].filter(Boolean).join(', ') || 'Queue administrator';

export default function PermissionsPanel(props: { service: PermissionService; directory: Pick<TicketService, 'searchUsers'> }): React.ReactElement {
  const [config, setConfig] = React.useState<AccessConfiguration>();
  const [person, setPerson] = React.useState<DirectoryUser>();
  const [role, setRole] = React.useState<AccessRole>('Requester');
  const [teamId, setTeamId] = React.useState<number>();
  const [queueAdmin, setQueueAdmin] = React.useState(false);
  const [loading, setLoading] = React.useState(true);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [success, setSuccess] = React.useState('');
  const [existing, setExisting] = React.useState<ExistingAccess[]>([]);
  const [filter, setFilter] = React.useState('');
  const [rosterBusy, setRosterBusy] = React.useState(false);
  const [rosterError, setRosterError] = React.useState('');
  const refreshRoster = React.useCallback(async (): Promise<void> => {
    setRosterBusy(true); setRosterError('');
    try { setExisting(await props.service.getExistingAccess()); }
    catch (e) { setRosterError(e instanceof Error ? e.message : 'Could not read existing access.'); }
    finally { setRosterBusy(false); }
  }, [props.service]);
  const load = React.useCallback(async (): Promise<void> => {
    setLoading(true); setConfig(undefined); setError('');
    try { setConfig(await props.service.load()); await refreshRoster(); } catch (e) { setError(e instanceof Error ? e.message : 'Could not verify access.'); }
    finally { setLoading(false); }
  }, [props.service, refreshRoster]);
  React.useEffect(() => { load().catch(() => undefined); }, [load]);
  const save = async (): Promise<void> => {
    if (!person) return;
    setBusy(true); setError(''); setSuccess('');
    try {
      setSuccess(await props.service.grant({ person, role, teamId: role === 'Agent' ? teamId : undefined, queueAdmin: role === 'Agent' && queueAdmin }, crypto.randomUUID()));
      setPerson(undefined);
      await refreshRoster();
    } catch (e) { setError(e instanceof Error ? e.message : 'Access grant failed. Review the access audit.'); }
    finally { setBusy(false); }
  };
  const selectedAccess = person && existing.find(row => row.email.toLowerCase() === person.email.toLowerCase() || row.loginName.toLowerCase() === person.key.toLowerCase());
  const requesterConflict = role === 'Requester' && selectedAccess && (selectedAccess.teams.length > 0 || selectedAccess.adminTeams.length > 0 || selectedAccess.governance || selectedAccess.siteOwner || selectedAccess.siteAdmin || selectedAccess.legacyAdmin);
  const query = filter.trim().toLowerCase();
  const filtered = existing.filter(row => [row.name, row.email, roleNames(row), ...row.teams, ...row.adminTeams].join(' ').toLowerCase().includes(query));
  const sitePagesMatch = window.location.pathname.match(/^(.*\/SitePages\/)/i);
  const basePagePath = sitePagesMatch ? sitePagesMatch[1] : `${window.location.pathname.replace(/\/+$/, '')}/SitePages/`;
  const operationsUrl = `${basePagePath}Operations.aspx`;
  const portalUrl = `${basePagePath}ServiceDesk.aspx`;

  return <section className={styles.permissions} aria-label="Service desk access configuration">
    <AppShellHeader
      workspaceTitle="Access & Security Administration"
      tabs={[
        { key: 'permissions', label: 'Access Control' },
        { key: 'operations', label: 'Ticket Queues', href: operationsUrl }
      ]}
      activeTab="permissions"
      onSelectTab={() => undefined}
      onRefresh={() => { refreshRoster().catch(() => undefined); }}
      refreshing={rosterBusy}
      switcher={{ label: 'Employee Portal', href: portalUrl, direction: 'toPortal' }}
    />
    <div className={styles.permissionsBody}>
    <header className={styles.header}>
      <div className={styles.eyebrow}><Icon iconName="Permissions" /> SERVICE DESK ADMINISTRATION</div>
      <h1>Access configuration</h1>
      <p>Give colleagues the access they need to request support, manage a queue or oversee operations.</p>
    </header>
    {loading && <Spinner label="Checking administrator access and queue configuration…" />}
    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
    {success && <MessageBar messageBarType={MessageBarType.success}>{success}</MessageBar>}
    {!loading && !config && <DefaultButton text="Check access again" onClick={() => { load().catch(() => undefined); }} />}
    {config && <><div className={styles.layout}>
      <div className={styles.form}>
        <h2>Add a person</h2>
        <PeoplePickerField label="Person" required service={props.directory} allowCustomEmail={false} disabled={busy}
          value={person?.email || ''} onChange={setPerson} description="Select an internal account from the SharePoint directory." />
        {person && <div className={styles.current} aria-live="polite"><strong>Current access for this person</strong>
          {rosterBusy ? <Spinner label="Reading current roles…" /> : rosterError ? <p>Current roles could not be loaded. Refresh existing access below.</p>
            : selectedAccess ? <><p>{roleNames(selectedAccess)}</p><p>Teams: {selectedAccess.teams.join(', ') || 'None'}</p><p>Queue administrator: {selectedAccess.adminTeams.join(', ') || 'None'}</p></>
              : <p>No membership found in the configured service desk groups.</p>}
          {requesterConflict && <p>Existing staff access must be reviewed separately before this person can become a requester only.</p>}
        </div>}
        <ChoiceGroup label="Access category" required selectedKey={role} disabled={busy}
          options={[{ key: 'Requester', text: 'Requester' }, { key: 'Agent', text: 'Agent' }, { key: 'Governance', text: 'Governance and Administration' }]}
          onChange={(_, option) => { setRole(option?.key as AccessRole); setQueueAdmin(false); setSuccess(''); }} />
        {role === 'Agent' && <div className={styles.teamFields}>
          <Dropdown label="Support team / queue" required placeholder="Select a support team" selectedKey={teamId} disabled={busy}
            options={config.teams.map(team => ({ key: team.id, text: team.title }))} onChange={(_, option) => setTeamId(option?.key as number)} />
          <Checkbox label="Make this person a queue administrator for this team" checked={queueAdmin} disabled={busy} onChange={(_, checked) => setQueueAdmin(!!checked)} />
          <p className={styles.help}>Queue administrators can assign and reassign tickets in their team. Other queue access requires a separate grant.</p>
        </div>}
        <div className={styles.review} aria-live="polite">
          <strong>Access to be added</strong>
          <p>{role === 'Requester' ? 'Raise requests, follow their own tickets and reply to public updates. Private submission and upload folders are created automatically.'
            : role === 'Agent' ? `Requester access plus ${config.teams.find(team => team.id === teamId)?.title || 'the selected support team'} queue access${queueAdmin ? ', with assignment and reassignment rights' : ''}.`
            : `Requester access, Operations Desk oversight and queue administration across all ${config.teams.length} configured teams, including ticket conversations and internal notes.`}</p>
          <p className={styles.help}>This adds access and retains existing grants. Requester-only grants are blocked when the person already has a staff role.</p>
        </div>
        <PrimaryButton text={busy ? 'Applying and verifying…' : 'Grant access'} disabled={busy || rosterBusy || !!rosterError || !!requesterConflict || !person || (role === 'Agent' && !teamId)} onClick={() => { save().catch(() => undefined); }} />
        {busy && <Spinner label="Provisioning private folders and checking SharePoint permissions. Keep this page open." />}
      </div>
      <aside className={styles.aside}>
        <Icon iconName="Shield" className={styles.shield} />
        <h2>Controlled in SharePoint</h2>
        <p>Only a site collection administrator can use this form. Governance access does not grant permission to change site security.</p>
        <p>Each grant is recorded with the signed-in administrator and SharePoint timestamp. Success means the requested folder permissions and memberships were read back.</p>
        <a href={operationsUrl}>Open Operations Desk</a>
      </aside>
    </div>
      <section className={styles.existing} aria-label="Existing service desk permissions">
        <div className={styles.rosterHeading}><h2>Existing access</h2><DefaultButton text="Refresh existing access" disabled={busy || rosterBusy} onClick={() => { refreshRoster().catch(() => undefined); }} /></div>
        <p className={styles.help}>Current SharePoint group memberships and site collection administrators. Direct grants and other SharePoint permissions may also apply. This table does not remove or change access.</p>
        <TextField label="Filter existing access" placeholder="Search by person, email, role or team" value={filter} onChange={(_, value) => setFilter(value || '')} />
        {rosterError && <MessageBar messageBarType={MessageBarType.error}>{rosterError}</MessageBar>}
        {rosterBusy ? <Spinner label="Reading existing SharePoint memberships…" /> : <>
          <p aria-live="polite">{filtered.length} {filtered.length === 1 ? 'person' : 'people'}</p>
          <div className={styles.table} role="region" aria-label="Existing access table" tabIndex={0}>
            <DetailsList items={filtered} selectionMode={SelectionMode.none} getKey={row => String(row.id)} columns={[
              { key: 'person', name: 'Person', minWidth: 190, onRender: (row: ExistingAccess) => <div><strong>{row.name}</strong><div>{row.email}</div></div> },
              { key: 'roles', name: 'Access roles', minWidth: 180, isMultiline: true, onRender: (row: ExistingAccess) => roleNames(row) },
              { key: 'teams', name: 'Teams / queues', minWidth: 190, isMultiline: true, onRender: (row: ExistingAccess) => row.teams.join(', ') || 'None' },
              { key: 'leads', name: 'Queue administrator', minWidth: 190, isMultiline: true, onRender: (row: ExistingAccess) => row.adminTeams.join(', ') || 'None' }
            ]} />
          </div>
          {!filtered.length && <p>{existing.length ? 'No people match this filter.' : 'No people were found in the configured access groups.'}</p>}
        </>}
      </section>
    </>}
    </div>
  </section>;
}
