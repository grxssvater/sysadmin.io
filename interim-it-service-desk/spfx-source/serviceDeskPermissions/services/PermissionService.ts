import { SPHttpClient } from '@microsoft/sp-http';
import { DirectoryUser } from '../../serviceDesk/domain/tickets';

export type AccessRole = 'Requester' | 'Agent' | 'Governance';
export interface QueueTeam { id: number; title: string; leadGroupId: number; }
export interface AccessConfiguration { automationId: number; ownersId: number; visitorsId: number; governanceId: number; teams: QueueTeam[]; }
interface User { Id: number; LoginName: string; Email: string; IsSiteAdmin?: boolean; PrincipalType: number; IsEmailAuthenticationGuestUser?: boolean; IsShareByEmailGuestUser?: boolean; }
interface Binding { Id: number; Name: string; }
interface Assignment { PrincipalId: number; Member: { LoginName: string }; RoleDefinitionBindings: Binding[]; }
interface RoleDefinition { Id: number; BasePermissions: { High: string; Low: string }; }
export interface GrantAccess { person: DirectoryUser; role: AccessRole; teamId?: number; queueAdmin: boolean; }
export interface ExistingAccess { id: number; name: string; email: string; loginName: string; requester: boolean; governance: boolean; siteOwner: boolean; siteAdmin: boolean; legacyAdmin: boolean; teams: string[]; adminTeams: string[]; }
const list = (title: string): string => `web/lists/getbytitle('${title}')`;
const quote = (value: string): string => value.replace(/'/g, "''");
const safeId = (value: number): number => {
  if (!Number.isSafeInteger(value) || value < 1 || value > 2147483647) throw new Error('Invalid SharePoint identity.');
  return value;
};

/** Uses the signed-in site collection administrator. No elevated identity or secrets in SPFx. */
export class PermissionService {
  public constructor(private readonly client: SPHttpClient, private readonly siteUrl: string) {}

  private async request<T>(path: string, body?: object, merge = false): Promise<T> {
    const headers = { Accept: 'application/json;odata=nometadata', 'odata-version': '', 'Cache-Control': 'no-cache',
      ...(body ? { 'Content-Type': 'application/json;odata=nometadata' } : {}),
      ...(merge ? { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' } : {}) };
    const url = `${this.siteUrl}/_api/${path}`;
    const response = body === undefined
      ? await this.client.get(url, SPHttpClient.configurations.v1, { headers, cache: 'no-store' })
      : await this.client.post(url, SPHttpClient.configurations.v1, { headers, body: JSON.stringify(body) });
    if (!response.ok) {
      if (response.status === 401 || response.status === 403) throw new Error('SharePoint denied this operation. A site collection administrator must manage access.');
      throw new Error(`SharePoint could not complete the access operation (HTTP ${response.status}). Inspect the audit entry before retrying.`);
    }
    return response.status === 204 ? undefined as T : response.json();
  }

  private async rows<T>(path: string): Promise<T[]> {
    const rows: T[] = [];
    let next: string | undefined = path;
    const seen = new Set<string>();
    while (next) {
      if (seen.has(next)) throw new Error('SharePoint returned a repeated access page.');
      seen.add(next);
      const result: { value: T[]; 'odata.nextLink'?: string; '@odata.nextLink'?: string } = await this.request(next);
      if (!Array.isArray(result.value)) throw new Error('Unexpected SharePoint access response.');
      rows.push(...result.value);
      const link = result['odata.nextLink'] || result['@odata.nextLink'];
      if (link) {
        const url = new URL(link, `${this.siteUrl}/_api/`);
        const allowed = `${this.siteUrl}/_api/`;
        if (!url.href.startsWith(allowed)) throw new Error('SharePoint returned an unexpected access page location.');
        next = url.href.slice(allowed.length);
      } else next = undefined;
    }
    return rows;
  }

  public async canManage(): Promise<boolean> {
    return (await this.request<User>('web/currentuser?$select=Id,IsSiteAdmin')).IsSiteAdmin === true;
  }

  public async load(): Promise<AccessConfiguration> {
    if (!await this.canManage()) throw new Error('Only a site collection administrator can configure service desk access.');
    const rows = await this.rows<{ Payload: string; Ready: boolean }>(`${list('SD Access Configuration')}/items?$select=Payload,Ready&$top=2`);
    if (rows.length !== 1 || !rows[0].Ready) throw new Error('Access configuration is not ready. Complete the server provisioning and queue-worker checks first.');
    const config: AccessConfiguration = JSON.parse(rows[0].Payload);
    [config.automationId, config.ownersId, config.visitorsId, config.governanceId].forEach(safeId);
    if (!config.teams?.length) throw new Error('No approved queues are configured.');
    config.teams.forEach(team => { safeId(team.id); safeId(team.leadGroupId); });
    return config;
  }

  public async getExistingAccess(): Promise<ExistingAccess[]> {
    const config = await this.load();
    const known = new Map<number, ExistingAccess>();
    const person = (user: User & { Title?: string }): ExistingAccess => {
      let row = known.get(user.Id);
      if (!row) {
        row = { id: user.Id, name: user.Title || user.Email || user.LoginName, email: user.Email || '', loginName: user.LoginName,
          requester: false, governance: false, siteOwner: false, siteAdmin: !!user.IsSiteAdmin,
          legacyAdmin: false,
          teams: [], adminTeams: [] };
        known.set(user.Id, row);
      }
      return row;
    };
    const groups = [
      { id: config.visitorsId, kind: 'requester', title: '' }, { id: config.governanceId, kind: 'governance', title: '' },
      { id: config.ownersId, kind: 'owner', title: '' },
      ...config.teams.map(team => ({ id: team.id, kind: 'team', title: team.title })),
      ...config.teams.map(team => ({ id: team.leadGroupId, kind: 'lead', title: team.title }))
    ];
    const rosters = await Promise.all(groups.map(group => this.rows<User & { Title?: string }>(
      `web/sitegroups/getbyid(${safeId(group.id)})/users?$select=Id,Title,Email,LoginName,PrincipalType,IsSiteAdmin&$top=100`)));
    rosters.forEach((users, index) => users.forEach(user => {
      if (user.PrincipalType !== 1 || user.Id === config.automationId || user.LoginName.includes('app@sharepoint')) return;
      const row = person(user), group = groups[index];
      if (group.kind === 'requester') row.requester = true;
      if (group.kind === 'governance') row.governance = true;
      if (group.kind === 'owner') row.siteOwner = true;
      if (group.kind === 'team') row.teams.push(group.title);
      if (group.kind === 'lead') row.adminTeams.push(group.title);
    }));
    const siteAdmins = await this.rows<User & { Title?: string }>('web/siteusers?$select=Id,Title,Email,LoginName,PrincipalType,IsSiteAdmin&$filter=IsSiteAdmin eq true&$top=100');
    siteAdmins.filter(user => user.PrincipalType === 1 && !user.LoginName.includes('app@sharepoint')).forEach(user => { person(user).siteAdmin = true; });
    return Array.from(known.values()).sort((a, b) => a.name.localeCompare(b.name));
  }

  private async grantRead(scope: string, principal: number, role: number): Promise<void> {
    const assignments = await this.rows<Assignment>(`${scope}/roleassignments?$expand=RoleDefinitionBindings`);
    if (!assignments.some(a => a.PrincipalId === principal && a.RoleDefinitionBindings.some(b => b.Id === role))) {
      await this.request(`${scope}/roleassignments/addroleassignment(principalid=${safeId(principal)},roledefid=${safeId(role)})`, {});
    }
    const verified = await this.rows<Assignment>(`${scope}/roleassignments?$expand=RoleDefinitionBindings`);
    if (!verified.some(a => a.PrincipalId === principal && a.RoleDefinitionBindings.some(b => b.Id === role))) throw new Error('Permission read-back failed.');
  }

  private async addMember(group: number, user: User): Promise<void> {
    const path = `web/sitegroups/getbyid(${safeId(group)})/users`;
    const members = await this.rows<{ Id: number }>(`${path}?$select=Id`);
    if (!members.some(member => member.Id === user.Id)) await this.request(path, { LoginName: user.LoginName });
    const verified = await this.rows<{ Id: number }>(`${path}?$select=Id`);
    if (!verified.some(member => member.Id === user.Id)) throw new Error('Group membership read-back failed.');
  }

  private async assertRequesterPermissions(user: User): Promise<void> {
    for (const scope of ['web', list('SD Requests'), list('SD Processing')]) {
      const result = await this.request<{ Low?: string; GetUserEffectivePermissions?: { Low: string } }>(
        `${scope}/getusereffectivepermissions(@u)?@u='${encodeURIComponent(quote(user.LoginName))}'`);
      const low = Number(result.GetUserEffectivePermissions?.Low ?? result.Low);
      if (!Number.isFinite(low)) throw new Error('Could not verify existing effective permissions.');
      const forbidden = scope === 'web' ? (4 | 2048 | 33554432 | 1073741824) : (1 | 2 | 4 | 8 | 2048 | 33554432);
      if ((low & forbidden) !== 0) throw new Error('This person already has elevated site or protected-register permissions. Review existing access before granting requester-only access.');
    }
  }

  private assertPrivate(assignments: Assignment[], config: AccessConfiguration, user?: User, roleId?: number): void {
    for (const a of assignments) {
      if ([config.ownersId, config.automationId].indexOf(a.PrincipalId) >= 0 || a.Member?.LoginName?.includes('app@sharepoint')) continue;
      const substantive = a.RoleDefinitionBindings.filter(b => b.Name !== 'Limited Access');
      if (!substantive.length) continue;
      if (user && a.PrincipalId === user.Id && substantive.length === 1 && substantive[0].Id === roleId) continue;
      throw new Error('A private intake or upload folder has an unexpected audience. Access stopped for administrator review.');
    }
  }

  private async provisionFolder(title: string, user: User, config: AccessConfiguration, role: number): Promise<void> {
    const scope = list(title);
    const root = await this.request<{ ServerRelativeUrl: string }>(`${scope}/RootFolder?$select=ServerRelativeUrl`);
    this.assertPrivate(await this.rows<Assignment>(`${scope}/roleassignments?$expand=Member,RoleDefinitionBindings`), config);
    const name = `User-${safeId(user.Id)}`;
    const folders = await this.rows<{ Name: string }>(`${scope}/RootFolder/Folders?$select=Name&$filter=Name eq '${name}'`);
    if (!folders.length) {
      const result = await this.request<{ value: { HasException: boolean }[] }>(`${scope}/AddValidateUpdateItemUsingPath`, {
        listItemCreateInfo: { FolderPath: { DecodedUrl: `${new URL(this.siteUrl).origin}${root.ServerRelativeUrl}` }, UnderlyingObjectType: 1 },
        formValues: [{ FieldName: 'Title', FieldValue: name }, { FieldName: 'FileLeafRef', FieldValue: name }, { FieldName: 'ContentTypeId', FieldValue: '0x0120' }],
        bNewDocumentUpdate: false
      });
      if (!result.value?.length || result.value.some(field => field.HasException)) throw new Error('Private folder creation failed.');
    }
    // Resolve the folder once, then mutate/check its canonical list-item identity.
    // The folder alias and a repeated cached GET can retain pre-mutation metadata.
    const resolved = await this.request<{ Id?: number; ID?: number }>(
      `web/GetFolderByServerRelativeUrl('${quote(`${root.ServerRelativeUrl}/${name}`)}')/ListItemAllFields?$select=Id`);
    const folder = `${scope}/items(${safeId(resolved.Id ?? resolved.ID ?? 0)})`;
    this.assertPrivate(await this.rows<Assignment>(`${folder}/roleassignments?$expand=Member,RoleDefinitionBindings`), config, user, role);
    const state = await this.request<{ HasUniqueRoleAssignments: boolean }>(`${folder}?$select=HasUniqueRoleAssignments`);
    if (!state.HasUniqueRoleAssignments) await this.request(`${folder}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)`, {});
    await this.grantRead(folder, user.Id, role);
    this.assertPrivate(await this.rows<Assignment>(`${folder}/roleassignments?$expand=Member,RoleDefinitionBindings`), config, user, role);
    // Retry reads only for brief permission metadata propagation; never waive the isolation check.
    for (let attempt = 0; attempt < 3; attempt++) {
      const verified = await this.request<{ HasUniqueRoleAssignments: boolean }>(`${folder}?$select=HasUniqueRoleAssignments`);
      if (verified.HasUniqueRoleAssignments === true) return;
      if (attempt < 2) await new Promise<void>(resolve => { setTimeout(resolve, 250 * (attempt + 1)); });
    }
    throw new Error('Private folder isolation read-back failed.');
  }

  public async grant(input: GrantAccess, operationId: string): Promise<string> {
    if (['Requester', 'Agent', 'Governance'].indexOf(input.role) < 0) throw new Error('Select a valid access category.');
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(operationId)) throw new Error('Invalid access operation.');
    const config = await this.load(); // Recheck the signed-in actor on every grant.
    const team = config.teams.find(t => t.id === input.teamId);
    if (input.role === 'Agent' && !team) throw new Error('Select an approved support team.');
    if (input.role !== 'Agent' && input.queueAdmin) throw new Error('Queue administrator applies only to the Agent category.');
    if (!input.person.key?.startsWith('i:0#.f|membership|') || input.person.key.toLowerCase().includes('#ext#')) throw new Error('Select an internal person from the SharePoint directory results.');
    const user = await this.request<User>('web/ensureuser', { logonName: input.person.key });
    safeId(user.Id);
    if (user.PrincipalType !== 1 || user.IsEmailAuthenticationGuestUser || user.IsShareByEmailGuestUser || user.LoginName.toLowerCase().includes('#ext#') || user.Id === config.automationId) throw new Error('Select an internal user account. Automation and guest accounts cannot be enrolled here.');
    const groups = await this.rows<{ Id: number }>(`web/siteusers/getbyid(${user.Id})/groups?$select=Id`);
    const privileged = [config.ownersId, config.governanceId, ...config.teams.map(t => t.id), ...config.teams.map(t => t.leadGroupId)];
    if (input.role === 'Requester' && (user.IsSiteAdmin || groups.some(g => privileged.indexOf(g.Id) >= 0))) throw new Error('This person already has staff or administrator access. Requester-only access requires a separate review of their existing permissions.');
    if (input.role === 'Requester') await this.assertRequesterPermissions(user);
    const read = await this.request<RoleDefinition>("web/roledefinitions/getbyname('Read')?$select=Id,BasePermissions");
    const submit = await this.request<RoleDefinition>("web/roledefinitions/getbyname('SD Submit and read own')?$select=Id,BasePermissions");
    // Edit, Delete, ManageLists and ManagePermissions must never enter the add/read role.
    const low = Number(submit.BasePermissions.Low) >>> 0;
    if ((low & (4 | 8 | 256 | 2048 | 33554432)) !== 0 || low !== ((Number(read.BasePermissions.Low) | 2) >>> 0) || submit.BasePermissions.High !== read.BasePermissions.High) throw new Error('The custom submission permission level is unsafe.');
    const auditPath = `${list('SD Access Audit')}/items`;
    const previous = await this.rows<{ Id: number; Status: string }>(`${auditPath}?$select=Id,Status&$filter=OperationId eq '${operationId}'&$top=2`);
    if (previous.length) throw new Error('This access operation already has an audit record. Review it and start a fresh checked grant.');
    const audit = await this.request<{ Id: number }>(auditPath, { Title: `${input.role} access`, OperationId: operationId, TargetUser: user.LoginName,
      AccessRole: input.role, TeamId: team?.id || 0, QueueAdmin: input.queueAdmin, Status: 'Applying', Details: 'Grant started by the authenticated site collection administrator.' });
    try {
      for (const title of ['SD Submissions', 'SD Actions', 'SD Upload Staging']) await this.provisionFolder(title, user, config, submit.Id);
      await this.grantRead(list('SD Categories'), user.Id, read.Id);
      await this.grantRead(list('SD Attachment Policy'), user.Id, read.Id);
      if (input.role === 'Agent' && team) {
        await this.addMember(team.id, user);
        if (input.queueAdmin) await this.addMember(team.leadGroupId, user);
      }
      if (input.role === 'Governance') {
        for (const queue of config.teams) {
          await this.addMember(queue.id, user);
          await this.addMember(queue.leadGroupId, user);
        }
        await this.addMember(config.governanceId, user);
      }
      // Portal access is granted last, after private intake and staff access are verified.
      await this.addMember(config.visitorsId, user);
      if (input.role === 'Requester') await this.assertRequesterPermissions(user);
      await this.request(`${auditPath}(${safeId(audit.Id)})`, { Status: 'Verified', Details: 'Private folder permissions, category access and requested group memberships read back successfully. Existing grants retained.' }, true);
      return `Access verified for ${user.Email || input.person.email}. Audit reference ${audit.Id}. Ask the person to refresh their portal session.`;
    } catch (error) {
      try { await this.request(`${auditPath}(${safeId(audit.Id)})`, { Status: 'Needs review', Details: 'The grant did not complete. Partial changes may remain; inspect permissions before starting another grant.' }, true); } catch { /* Original failure and Applying audit remain visible. */ }
      throw new Error(`${error instanceof Error ? error.message : 'Access grant failed.'} Audit reference ${audit.Id}. Partial changes may remain; inspect access before retrying.`);
    }
  }
}
