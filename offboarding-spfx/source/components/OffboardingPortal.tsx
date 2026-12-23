import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, Icon, IconButton, MessageBar, MessageBarType, PrimaryButton, TextField, ThemeProvider } from '@fluentui/react';
import { ISPHttpClientOptions, MSGraphClientV3, SPHttpClient } from '@microsoft/sp-http';
import { createExampleOrgFluentTheme, getExampleOrgCssVariables } from '../../designSystem/fluentTheme';
import styles from './OffboardingPortal.module.scss';

interface IProps { graphClient?: MSGraphClientV3; spHttpClient: SPHttpClient; webUrl: string; requestListName: string; requestedBy: string; isDarkTheme: boolean; }
interface IUser { id: string; displayName: string; upn: string; department?: string; jobTitle?: string; }
interface IRequest extends IUser { immediate: boolean; scheduledFor: string; mailboxRecipients: string; notes: string; }
interface IRecentRequest { id: number; displayName: string; upn: string; executionMode: string; scheduledFor?: string; status: string; created?: string; requestedBy?: string; mailboxRecipients?: string; notes?: string; }
interface IGraphUser { id: string; displayName?: string; userPrincipalName?: string; department?: string; jobTitle?: string; }
interface IGraphUserResponse { value?: IGraphUser[]; }
interface IPeoplePickerEntity { Key?: string; DisplayText?: string; EntityData?: { Email?: string; Department?: string; JobTitle?: string; } }
interface IPeoplePickerResponse { d?: { ClientPeoplePickerSearchUser?: string }; ClientPeoplePickerSearchUser?: string; }
type QueueFilter = 'Active' | 'Scheduled' | 'Completed' | 'Failed' | 'All';

const AUDIT_LIST_NAME = 'Offboarding Audit Log';
const DIRECTORY_CACHE_LIST_NAME = 'Offboarding Directory Cache';
const ACTIVE_STATUSES = ['scheduled', 'queued for immediate execution', 'running'];
const initials = (user: Pick<IUser, 'displayName' | 'upn'>): string => (user.displayName || user.upn).split(/[\s@._-]+/).filter(Boolean).slice(0, 2).map(part => part[0]).join('').toUpperCase();
const escapeOData = (value: string): string => value.replace(/'/g, "''");
const escapeGraphSearch = (value: string): string => value.replace(/[\\"]/g, '\\$&');
const isActive = (status: string): boolean => ACTIVE_STATUSES.indexOf(status.toLowerCase()) >= 0;
const twoDigits = (value: number): string => value < 10 ? `0${value}` : String(value);
const formatDateTime = (value?: string): string => {
  if (!value) return '—';
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? value : new Intl.DateTimeFormat('en-NG', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', timeZone: 'Africa/Lagos' }).format(date);
};
const inputDateTime = (value?: string): string => {
  if (!value) return '';
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return '';
  const wat = new Date(date.getTime() + 60 * 60 * 1000);
  return `${wat.getUTCFullYear()}-${twoDigits(wat.getUTCMonth() + 1)}-${twoDigits(wat.getUTCDate())}T${twoDigits(wat.getUTCHours())}:${twoDigits(wat.getUTCMinutes())}`;
};

const OffboardingPortal: React.FC<IProps> = ({ graphClient, spHttpClient, webUrl, requestListName, requestedBy, isDarkTheme }) => {
  const [query, setQuery] = React.useState(''); const [matches, setMatches] = React.useState<IUser[]>([]); const [requests, setRequests] = React.useState<IRequest[]>([]);
  const [recentRequests, setRecentRequests] = React.useState<IRecentRequest[]>([]); const [loadingRecent, setLoadingRecent] = React.useState(true); const [filter, setFilter] = React.useState<QueueFilter>('Active');
  const [error, setError] = React.useState(''); const [errorRetryable, setErrorRetryable] = React.useState(false); const [success, setSuccess] = React.useState(''); const [saving, setSaving] = React.useState(false); const [updating, setUpdating] = React.useState(false);
  const [confirmImmediate, setConfirmImmediate] = React.useState(false); const [cancelTarget, setCancelTarget] = React.useState<IRecentRequest | undefined>(); const [scheduleTarget, setScheduleTarget] = React.useState<IRecentRequest | undefined>(); const [scheduleValue, setScheduleValue] = React.useState('');
  const theme = React.useMemo(() => createExampleOrgFluentTheme(), []);
  const designTokens = React.useMemo(() => getExampleOrgCssVariables(), []);

  const loadRecentRequests = React.useCallback(async (): Promise<void> => {
    setLoadingRecent(true);
    try {
      const listName = escapeOData(requestListName); const select = 'ID,Title,UserPrincipalName,RequestedBy,ExecutionMode,ScheduledFor,MailboxAccessRecipients,Notes,Status,Created'; const headers = { Accept: 'application/json;odata=nometadata' };
      const [recentResponse, scheduledResponse] = await Promise.all([
        spHttpClient.get(`${webUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=${select}&$orderby=Created desc&$top=25`, SPHttpClient.configurations.v1, { headers }),
        spHttpClient.get(`${webUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=${select}&$filter=Status eq 'Scheduled'&$top=5000`, SPHttpClient.configurations.v1, { headers })
      ]);
      if (!recentResponse.ok || !scheduledResponse.ok) throw new Error('Could not load submitted requests.');
      const [recentData, scheduledData] = await Promise.all([recentResponse.json(), scheduledResponse.json()]); const byId = new Map<number, IRecentRequest>();
      ([...(recentData.value || []), ...(scheduledData.value || [])] as Array<{ ID?: number; Id?: number; Title?: string; UserPrincipalName?: string; RequestedBy?: string; ExecutionMode?: string; ScheduledFor?: string; MailboxAccessRecipients?: string; Notes?: string; Status?: string; Created?: string }>).forEach(item => {
        const id = item.ID || item.Id; if (!id) return;
        byId.set(id, { id, displayName: item.Title || item.UserPrincipalName || 'Unknown user', upn: item.UserPrincipalName || '', requestedBy: item.RequestedBy, executionMode: item.ExecutionMode || '', scheduledFor: item.ScheduledFor, mailboxRecipients: item.MailboxAccessRecipients, notes: item.Notes, status: item.Status || 'Pending', created: item.Created });
      });
      setRecentRequests(Array.from(byId.values()).sort((left, right) => (right.created || '').localeCompare(left.created || '')));
    } catch { setError('Could not load recent offboarding requests. Refresh the page to try again.'); setErrorRetryable(true); } finally { setLoadingRecent(false); }
  }, [requestListName, spHttpClient, webUrl]);
  React.useEffect(() => { void loadRecentRequests(); }, [loadRecentRequests]);

  const getDigest = async (): Promise<string> => { const response = await spHttpClient.post(`${webUrl}/_api/contextinfo`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata' } }); if (!response.ok) throw new Error('Could not start the request.'); return (await response.json()).FormDigestValue as string; };

  const searchSharePointDirectory = async (term: string): Promise<IUser[]> => {
    const digest = await getDigest();
    const response = await spHttpClient.post(
      `${webUrl}/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser`,
      SPHttpClient.configurations.v1,
      {
        headers: { Accept: 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose', 'X-RequestDigest': digest },
        body: JSON.stringify({
          queryParams: {
            __metadata: { type: 'SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters' },
            AllowEmailAddresses: true,
            AllowMultipleEntities: false,
            AllUrlZones: false,
            MaximumEntitySuggestions: 8,
            PrincipalSource: 15,
            PrincipalType: 1,
            QueryString: term,
            SharePointGroupID: 0
          }
        })
      }
    );
    if (!response.ok) throw new Error('The SharePoint directory fallback is unavailable.');
    const payload = await response.json() as IPeoplePickerResponse;
    const serialized = payload.d?.ClientPeoplePickerSearchUser || payload.ClientPeoplePickerSearchUser || '[]';
    const entities = JSON.parse(serialized) as IPeoplePickerEntity[];
    return entities.map(entity => {
      const upn = entity.EntityData?.Email || entity.Key?.split('|').pop() || '';
      return { id: entity.Key || upn, displayName: entity.DisplayText || upn, upn, department: entity.EntityData?.Department, jobTitle: entity.EntityData?.JobTitle };
    }).filter(person => !!person.upn && person.upn.includes('@'));
  };

  const searchDirectoryCache = async (term: string): Promise<IUser[]> => {
    const escapedTerm = escapeOData(term);
    const select = 'ID,Title,ObjectId,UserPrincipalName,Department,JobTitle';
    const headers = { Accept: 'application/json;odata=nometadata' };
    const base = `${webUrl}/_api/web/lists/getbytitle('${DIRECTORY_CACHE_LIST_NAME}')/items?$select=${select}&$top=8`;
    const [nameResponse, upnResponse] = await Promise.all([
      spHttpClient.get(`${base}&$filter=AccountEnabled eq 1 and startswith(Title,'${escapedTerm}')`, SPHttpClient.configurations.v1, { headers }),
      spHttpClient.get(`${base}&$filter=AccountEnabled eq 1 and startswith(UserPrincipalName,'${escapedTerm}')`, SPHttpClient.configurations.v1, { headers })
    ]);
    if (!nameResponse.ok || !upnResponse.ok) throw new Error('The directory cache is unavailable.');
    const [nameData, upnData] = await Promise.all([nameResponse.json(), upnResponse.json()]);
    const entries = [...(nameData.value || []), ...(upnData.value || [])] as Array<{ ID?: number; ObjectId?: string; Title?: string; UserPrincipalName?: string; Department?: string; JobTitle?: string }>;
    const unique = new Map<string, IUser>();
    entries.forEach(entry => {
      const upn = entry.UserPrincipalName || '';
      if (upn) unique.set(upn.toLowerCase(), { id: entry.ObjectId || String(entry.ID || upn), displayName: entry.Title || upn, upn, department: entry.Department, jobTitle: entry.JobTitle });
    });
    return Array.from(unique.values());
  };

  const searchUsers = async (value: string): Promise<void> => {
    setQuery(value); setError(''); setErrorRetryable(false); if (value.trim().length < 2) { setMatches([]); return; }
    try {
      const term = value.trim(); const fields = 'id,displayName,userPrincipalName,department,jobTitle'; let matchesFromGraph: IUser[] = [];
      if (graphClient) {
        try {
          let people: IGraphUser[] = [];
          if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(term)) {
            try { people = [await graphClient.api(`/users/${encodeURIComponent(term)}`).select(fields).get() as IGraphUser]; }
            catch (exactError) { if (!(exactError instanceof Error) || !/404/.test(exactError.message)) throw exactError; }
          }
          if (!people.length) people = (await graphClient.api('/users').header('ConsistencyLevel', 'eventual').search(`"displayName:${escapeGraphSearch(term)}" OR "userPrincipalName:${escapeGraphSearch(term)}"`).select(fields).top(8).get() as IGraphUserResponse).value || [];
          matchesFromGraph = people.filter(item => !!item.userPrincipalName).map(item => ({ id: item.id, displayName: item.displayName || item.userPrincipalName || '', upn: item.userPrincipalName || '', jobTitle: item.jobTitle, department: item.department }));
        } catch (graphError) {
          console.warn('Microsoft Graph directory search failed; using the SharePoint directory fallback.', graphError);
        }
      }
      if (matchesFromGraph.length) { setMatches(matchesFromGraph); return; }
      try {
        const peoplePickerMatches = await searchSharePointDirectory(term);
        if (peoplePickerMatches.length) { setMatches(peoplePickerMatches); return; }
      } catch (peoplePickerError) {
        console.warn('SharePoint People Picker directory search failed; using the synchronised directory cache.', peoplePickerError);
      }
      setMatches(await searchDirectoryCache(term));
    } catch { setError('Could not search the tenant directory. Try again or contact the M365 Admin team if the SharePoint directory service is unavailable.'); setErrorRetryable(true); }
  };
  const retryLastFailure = (): void => {
    setError(''); setErrorRetryable(false);
    if (query.trim().length >= 2) { searchUsers(query).catch(() => undefined); return; }
    loadRecentRequests().catch(() => undefined);
  };
  const addUser = (user: IUser): void => { if (!requests.some(item => item.upn.toLowerCase() === user.upn.toLowerCase())) setRequests([...requests, { ...user, immediate: false, scheduledFor: '', mailboxRecipients: '', notes: '' }]); setQuery(''); setMatches([]); };
  const updateDraft = (upn: string, changes: Partial<IRequest>): void => setRequests(requests.map(item => item.upn === upn ? { ...item, ...changes } : item));
  const patchRequest = async (id: number, body: Record<string, unknown>): Promise<void> => { const digest = await getDigest(); const response = await spHttpClient.post(`${webUrl}/_api/web/lists/getbytitle('${escapeOData(requestListName)}')/items(${id})`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'X-RequestDigest': digest, 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' }, body: JSON.stringify(body) }); if (!response.ok) throw new Error('The request could not be updated.'); };
  const addAudit = async (body: Record<string, unknown>): Promise<void> => { const digest = await getDigest(); const response = await spHttpClient.post(`${webUrl}/_api/web/lists/getbytitle('${AUDIT_LIST_NAME}')/items`, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'X-RequestDigest': digest }, body: JSON.stringify(body) }); if (!response.ok) throw new Error('The request was updated, but the audit record could not be added.'); };
  const submitRequests = async (): Promise<void> => {
    setConfirmImmediate(false); setSaving(true); setError(''); setErrorRetryable(false);
    try {
      const digest = await getDigest();
      for (const item of requests) {
        const body = { Title: item.displayName, UserPrincipalName: item.upn, DisplayName: item.displayName, RequestedBy: requestedBy, ExecutionMode: item.immediate ? 'Immediate' : 'Scheduled', ScheduledFor: item.immediate ? null : new Date(item.scheduledFor).toISOString(), MailboxAccessRecipients: item.mailboxRecipients, Notes: item.notes, Status: item.immediate ? 'Queued for immediate execution' : 'Scheduled', AutomationTriggered: false };
        const options: ISPHttpClientOptions = { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'X-RequestDigest': digest }, body: JSON.stringify(body) }; const response = await spHttpClient.post(`${webUrl}/_api/web/lists/getbytitle('${escapeOData(requestListName)}')/items`, SPHttpClient.configurations.v1, options);
        if (!response.ok) throw new Error(`Could not create the request for ${item.upn}. Check the list columns and your permissions.`); const created = await response.json();
        await spHttpClient.post(`${webUrl}/_api/web/lists/getbytitle('${AUDIT_LIST_NAME}')/items`, SPHttpClient.configurations.v1, { headers: options.headers, body: JSON.stringify({ Title: `Request submitted: ${item.upn}`, RequestId: created.ID || created.Id, UserPrincipalName: item.upn, EmployeeDisplayName: item.displayName, Action: 'Request submitted', PerformedBy: requestedBy, PerformedAt: new Date().toISOString(), Outcome: 'Queued', Detail: item.immediate ? 'Immediate offboarding request submitted from the Offboarding Centre.' : `Scheduled offboarding request submitted for ${new Date(item.scheduledFor).toLocaleString()}.` }) });
      }
      setSuccess(`${requests.length} request${requests.length === 1 ? '' : 's'} submitted. ${requests.some(item => item.immediate) ? 'Immediate requests are being dispatched.' : 'Scheduled requests are awaiting their selected time.'}`); setRequests([]); await loadRecentRequests();
    } catch (saveError) { setError(saveError instanceof Error ? saveError.message : 'Could not submit requests.'); setErrorRetryable(false); } finally { setSaving(false); }
  };
  const beginSubmit = (): void => { if (!requests.length || requests.some(item => !item.immediate && !item.scheduledFor)) { setError('Choose a final working time or select “Offboard immediately” for every user.'); setErrorRetryable(false); return; } if (requests.some(item => item.immediate)) { setConfirmImmediate(true); return; } void submitRequests(); };
  const cancelRequest = async (): Promise<void> => { if (!cancelTarget) return; setUpdating(true); try { await patchRequest(cancelTarget.id, { Status: 'Cancelled' }); await addAudit({ Title: `Request cancelled: ${cancelTarget.upn}`, RequestId: cancelTarget.id, UserPrincipalName: cancelTarget.upn, EmployeeDisplayName: cancelTarget.displayName, Action: 'Request cancelled', PerformedBy: requestedBy, PerformedAt: new Date().toISOString(), Outcome: 'Info', Detail: 'Scheduled offboarding request cancelled from the Offboarding Centre.' }); setSuccess(`Request ${cancelTarget.id} was cancelled and will not be dispatched.`); setCancelTarget(undefined); await loadRecentRequests(); } catch (updateError) { setError(updateError instanceof Error ? updateError.message : 'The request could not be cancelled.'); setErrorRetryable(false); } finally { setUpdating(false); } };
  const saveSchedule = async (): Promise<void> => { if (!scheduleTarget || !scheduleValue) return; setUpdating(true); try { const digest = await getDigest(); await patchRequest(scheduleTarget.id, { Status: 'Cancelled' }); const replacement = { Title: scheduleTarget.displayName, UserPrincipalName: scheduleTarget.upn, DisplayName: scheduleTarget.displayName, RequestedBy: scheduleTarget.requestedBy || requestedBy, ExecutionMode: 'Scheduled', ScheduledFor: new Date(scheduleValue).toISOString(), MailboxAccessRecipients: scheduleTarget.mailboxRecipients || '', Notes: scheduleTarget.notes || '', Status: 'Scheduled', AutomationTriggered: false }; const options: ISPHttpClientOptions = { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'X-RequestDigest': digest }, body: JSON.stringify(replacement) }; const response = await spHttpClient.post(`${webUrl}/_api/web/lists/getbytitle('${escapeOData(requestListName)}')/items`, SPHttpClient.configurations.v1, options); if (!response.ok) throw new Error('The replacement scheduled request could not be created.'); const created = await response.json(); await addAudit({ Title: `Request rescheduled: ${scheduleTarget.upn}`, RequestId: created.ID || created.Id, UserPrincipalName: scheduleTarget.upn, EmployeeDisplayName: scheduleTarget.displayName, Action: 'Request rescheduled', PerformedBy: requestedBy, PerformedAt: new Date().toISOString(), Outcome: 'Info', Detail: `Replaces cancelled request ${scheduleTarget.id}; scheduled for ${new Date(scheduleValue).toISOString()}.` }); setSuccess(`Request ${scheduleTarget.id} was replaced with request ${created.ID || created.Id}, scheduled for ${formatDateTime(new Date(scheduleValue).toISOString())}.`); setScheduleTarget(undefined); await loadRecentRequests(); } catch (updateError) { setError(updateError instanceof Error ? updateError.message : 'The schedule could not be updated.'); setErrorRetryable(false); } finally { setUpdating(false); } };
  const summary = React.useMemo(() => ({ scheduled: recentRequests.filter(item => item.status.toLowerCase() === 'scheduled').length, awaiting: recentRequests.filter(item => item.status.toLowerCase() === 'queued for immediate execution').length, completed: recentRequests.filter(item => item.status.toLowerCase() === 'completed').length, failed: recentRequests.filter(item => item.status.toLowerCase() === 'failed').length }), [recentRequests]);
  const groups = React.useMemo(() => { const matching = (item: IRecentRequest): boolean => filter === 'All' || (filter === 'Active' && isActive(item.status)) || item.status.toLowerCase() === filter.toLowerCase(); const grouped = new Map<string, IRecentRequest[]>(); recentRequests.filter(matching).forEach(item => { const key = item.upn.toLowerCase() || String(item.id); grouped.set(key, [...(grouped.get(key) || []), item]); }); return Array.from(grouped.values()).map(items => ({ user: items[0], items: items.sort((left, right) => (right.created || '').localeCompare(left.created || '')) })); }, [filter, recentRequests]);
  const auditUrl = (id: number): string => `${webUrl}/Lists/Offboarding%20Audit%20Log/AllItems.aspx?FilterField1=RequestId&FilterValue1=${id}`;
  return <ThemeProvider theme={theme}><section className={`${styles.portal} ${isDarkTheme ? styles.dark : ''}`} style={designTokens} aria-label="Offboarding Centre">
    <header className={styles.hero}><div className={styles.heroCopy}><span className={styles.kicker}>Identity operations</span><h1>Offboarding Centre</h1><p>Create secure, auditable exit requests and monitor every outcome in one place.</p></div><aside className={styles.heroMeta} aria-label="Workflow safeguards"><span className={styles.badge}><Icon iconName="Shield" aria-hidden="true" />Protected workflow</span><span>Every request is written to the audit log before automation can run.</span></aside></header>
    <div className={styles.messageRegion} aria-live="polite">{success && <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setSuccess('')}>{success}</MessageBar>}{error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')} actions={errorRetryable ? <DefaultButton text="Try again" onClick={retryLastFailure} /> : undefined}>{error}</MessageBar>}</div>
    <section className={styles.searchPanel} aria-labelledby="employee-search-heading"><div className={styles.sectionHeading}><div><span className={styles.sectionLabel}>Step 1</span><h2 id="employee-search-heading">Find an employee</h2></div><span className={styles.helperPill}>Tenant directory</span></div><TextField placeholder="Search by name or UPN" value={query} onChange={(_, value) => searchUsers(value || '').catch(() => undefined)} autoComplete="off" ariaLabel="Find an employee" /><p>Searches the entire ExampleOrg tenant directory. Select a result to prepare a request.</p>{matches.length > 0 ? <div className={styles.results} role="listbox" aria-label="Employee search results">{matches.map(user => <button type="button" role="option" key={user.upn} onClick={() => addUser(user)}><span className={styles.avatar}>{initials(user)}</span><span><strong>{user.displayName}</strong><small>{user.upn}{user.jobTitle ? ` · ${user.jobTitle}` : ''}</small></span><span className={styles.add}>Add employee <Icon iconName="Add" aria-hidden="true" /></span></button>)}</div> : query.trim().length >= 2 && !error ? <p className={styles.noResults} role="status">No directory matches yet. Check the spelling or enter the employee’s full UPN.</p> : null}</section>
    <section aria-labelledby="request-heading"><div className={styles.requestHeader}><div><span className={styles.sectionLabel}>Step 2</span><h2 id="request-heading">Prepare the request</h2><p>Each employee is handled independently. Scheduled offboarding is the default.</p></div><PrimaryButton text={saving ? 'Submitting…' : `Submit ${requests.length || ''} request${requests.length === 1 ? '' : 's'}`} disabled={!requests.length || saving} onClick={beginSubmit} /></div>{!requests.length ? <div className={styles.empty}><div className={styles.emptyMark} aria-hidden="true"><Icon iconName="Contact" /></div><h3>No employees added yet</h3><p>Search the tenant directory above to prepare an offboarding request.</p></div> : <div className={styles.cards}>{requests.map(item => <article className={styles.card} key={item.upn}><div className={styles.profile}><span className={styles.avatar}>{initials(item)}</span><div><h3>{item.displayName}</h3><p>{item.upn}</p>{item.department && <small>{item.department}</small>}</div><IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel={`Remove ${item.displayName}`} onClick={() => setRequests(requests.filter(entry => entry.upn !== item.upn))} /></div><div className={styles.executionChoices} aria-label={`Execution type for ${item.displayName}`}><button type="button" aria-pressed={!item.immediate} className={!item.immediate ? styles.choiceSelected : ''} onClick={() => updateDraft(item.upn, { immediate: false })}><Icon iconName="Calendar" aria-hidden="true" /><strong>Schedule offboarding</strong><span>Select the final working date and time.</span></button><button type="button" aria-pressed={item.immediate} className={item.immediate ? styles.choiceDanger : ''} onClick={() => updateDraft(item.upn, { immediate: true })}><Icon iconName="Warning" aria-hidden="true" /><strong>Offboard now</strong><span>Disables access as soon as automation runs.</span></button></div>{!item.immediate ? <TextField label="Final working date and time" type="datetime-local" value={item.scheduledFor} onChange={(_, value) => updateDraft(item.upn, { scheduledFor: value || '' })} required /> : <div className={styles.immediate} role="status"><Icon iconName="Info" aria-hidden="true" />Immediate execution disables sign-in, revokes sessions, removes licences and access. Mailbox access is granted only when recipients are specified below.</div>}<TextField label="Mailbox access recipient(s)" placeholder="Optional: operator@example.com; operator@example.com" value={item.mailboxRecipients} onChange={(_, value) => updateDraft(item.upn, { mailboxRecipients: value || '' })} /><p className={styles.fieldHelp}>{item.mailboxRecipients ? 'These are the only people who will receive mailbox access.' : 'No mailbox access will be granted.'}</p><TextField label="Operational notes" placeholder="Optional context for the audit record" value={item.notes} onChange={(_, value) => updateDraft(item.upn, { notes: value || '' })} multiline rows={2} /></article>)}</div>}</section>
    <section className={styles.operations} aria-label="Offboarding request operations"><div className={styles.summary}>{[['Scheduled', summary.scheduled], ['Awaiting dispatch', summary.awaiting], ['Completed', summary.completed], ['Failed', summary.failed]].map(([label, value]) => <div key={String(label)}><strong>{value}</strong><span>{label}</span></div>)}</div><div className={styles.queueHeader}><div><h2>Request queue</h2><p>Active requests are shown first. Historic requests remain available for audit.</p></div><button type="button" className={styles.refreshButton} onClick={() => { void loadRecentRequests(); }} disabled={loadingRecent}>{loadingRecent ? 'Refreshing…' : 'Refresh'}</button></div><div className={styles.filters} role="tablist" aria-label="Request queue filters">{(['Active', 'Scheduled', 'Completed', 'Failed', 'All'] as QueueFilter[]).map(option => <button type="button" role="tab" aria-selected={filter === option} className={filter === option ? styles.filterActive : ''} key={option} onClick={() => setFilter(option)}>{option}</button>)}</div>{loadingRecent ? <div className={styles.skeletons} aria-label="Loading requests"><span /><span /><span /></div> : !groups.length ? <p className={styles.queueMessage}>No {filter.toLowerCase()} offboarding requests found.</p> : <div className={styles.requestGroups}>{groups.map(group => <article className={styles.requestGroup} key={group.user.upn || group.user.id}><div className={styles.groupProfile}><span className={styles.avatar}>{initials(group.user)}</span><div><strong>{group.user.displayName}</strong><span>{group.user.upn}</span></div><small>{group.items.length > 1 ? `${group.items.length} requests` : '1 request'}</small></div>{group.items.map(request => <div className={styles.queueRow} key={request.id}><div><span className={styles.status} data-status={request.status.toLowerCase()}>{request.status}</span><strong>Request {request.id}</strong></div><div className={styles.queueTiming}><span>{request.executionMode === 'Scheduled' ? `Will run ${formatDateTime(request.scheduledFor)}` : `Submitted ${formatDateTime(request.created)}`}</span><small>{request.status.toLowerCase() === 'completed' ? `Completed request; submitted ${formatDateTime(request.created)}` : `Requested by ${request.requestedBy || '—'}`}</small></div><div className={styles.rowActions}>{request.status.toLowerCase() === 'scheduled' && <><button type="button" onClick={() => { setScheduleTarget(request); setScheduleValue(inputDateTime(request.scheduledFor)); }}>Edit schedule</button><button type="button" className={styles.cancelAction} onClick={() => setCancelTarget(request)}>Cancel</button></>}<a href={auditUrl(request.id)} target="_blank" rel="noreferrer">View audit</a></div></div>)}</article>)}</div>}</section>
    <footer>Each request is logged in SharePoint. The protected automation records dispatch, completion, failure, cancellation, and the operator responsible.</footer>
    <Dialog hidden={!confirmImmediate} onDismiss={() => setConfirmImmediate(false)} dialogContentProps={{ type: DialogType.normal, title: 'Confirm immediate offboarding', subText: `You are about to offboard ${requests.filter(item => item.immediate).map(item => item.displayName).join(', ')} now.` }} modalProps={{ isBlocking: true }}><p>Sign-in will be disabled, sessions revoked, licences and access removed. Mailbox access is granted only to the recipients listed on each request.</p><DialogFooter><PrimaryButton text="Offboard now" onClick={() => { void submitRequests(); }} /><DefaultButton text="Return to request" onClick={() => setConfirmImmediate(false)} /></DialogFooter></Dialog>
    <Dialog hidden={!cancelTarget} onDismiss={() => setCancelTarget(undefined)} dialogContentProps={{ type: DialogType.normal, title: 'Cancel scheduled offboarding', subText: cancelTarget ? `Cancel request ${cancelTarget.id} for ${cancelTarget.displayName}?` : '' }} modalProps={{ isBlocking: true }}><p>This changes the request to Cancelled and prevents its scheduled dispatch.</p><DialogFooter><PrimaryButton text={updating ? 'Cancelling…' : 'Cancel request'} disabled={updating} onClick={() => { void cancelRequest(); }} /><DefaultButton text="Keep request" onClick={() => setCancelTarget(undefined)} /></DialogFooter></Dialog>
    <Dialog hidden={!scheduleTarget} onDismiss={() => setScheduleTarget(undefined)} dialogContentProps={{ type: DialogType.normal, title: 'Edit scheduled offboarding', subText: scheduleTarget ? `Request ${scheduleTarget.id} for ${scheduleTarget.displayName}` : '' }} modalProps={{ isBlocking: true }}><TextField label="New final working date and time" type="datetime-local" value={scheduleValue} onChange={(_, value) => setScheduleValue(value || '')} required /><DialogFooter><PrimaryButton text={updating ? 'Saving…' : 'Save schedule'} disabled={!scheduleValue || updating} onClick={() => { void saveSchedule(); }} /><DefaultButton text="Cancel" onClick={() => setScheduleTarget(undefined)} /></DialogFooter></Dialog>
  </section></ThemeProvider>;
};
export default OffboardingPortal;
