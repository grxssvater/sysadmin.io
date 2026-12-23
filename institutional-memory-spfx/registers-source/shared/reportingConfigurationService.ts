import { SPHttpClient, ISPHttpClientOptions, SPHttpClientResponse } from '@microsoft/sp-http';
import { permissions, RegisterError } from './registerLogic';
import { PermissionMask, VersionRecord } from './contracts';
import { ReportingConfigurationSchema, ReportingRoute, ReportingRouteDraft, REPORTING_CONFIGURATION_LIST, validateRouteDraft } from './reportingConfiguration';

export class ReportingConfigurationService {
  private readonly base: string;
  private saving = false;
  public constructor(private readonly client: SPHttpClient, private readonly webUrl: string) {
    this.base = webUrl + "/_api/web/lists(guid'" + REPORTING_CONFIGURATION_LIST + "')";
  }
  private async request(url: string, options?: ISPHttpClientOptions): Promise<SPHttpClientResponse> {
    let response: SPHttpClientResponse;
    try {
      response = options ? await this.client.post(url, SPHttpClient.configurations.v1, options) : await this.client.get(url, SPHttpClient.configurations.v1, {
        headers: { Accept: 'application/json;odata=nometadata', 'OData-Version': '3.0', 'Cache-Control': 'no-cache' }
      });
    } catch {
      throw new RegisterError(0, options ? 'Connection interrupted. The change may have saved. Refresh before trying again.' : 'Cannot reach SharePoint. Refresh the page.');
    }
    if (!response.ok) {
      const message = response.status === 412 ? 'This route changed while you were editing. Your entries are kept. Refresh the route and review them before saving.'
        : response.status === 403 ? 'You do not have permission to change this route.'
        : response.status === 401 ? 'Your sign-in has expired. Sign in and refresh.'
        : 'SharePoint could not complete the request. Refresh before trying again.';
      throw new RegisterError(response.status, message + (response.headers.get('SPRequestGuid') ? ' Reference: ' + response.headers.get('SPRequestGuid') : ''));
    }
    return response;
  }
  private async json<T>(url: string): Promise<T> { return (await this.request(url)).json(); }
  private async all<T>(url: string): Promise<T[]> {
    const items: T[] = []; const seen = new Set<string>(); let next: string | undefined = url;
    const root = new URL(this.webUrl);
    while (next) {
      const page: URL = new URL(next, this.webUrl);
      if (page.origin !== root.origin || page.pathname.indexOf(root.pathname + '/_api/') !== 0 || seen.has(page.href)) throw new Error('SharePoint returned an invalid continuation link.');
      seen.add(page.href);
      const result: {value:T[];'@odata.nextLink'?:string;'odata.nextLink'?:string} = await this.json<{value:T[];'@odata.nextLink'?:string;'odata.nextLink'?:string}>(page.href);
      if (!Array.isArray(result.value)) throw new Error('Unexpected SharePoint response.');
      items.push(...result.value); next = result['@odata.nextLink'] || result['odata.nextLink'];
    }
    return items;
  }
  public async schema(): Promise<ReportingConfigurationSchema> {
    const wanted = ['Title','IMSubsidiary','IMBusinessHeadEmail','IMReportingMode','IMLibraryId','IMIntakeFolderPath'];
    const fields = await this.all<{InternalName:string;TypeAsString:string;Required:boolean;MaxLength?:number}>(this.base + '/fields?$select=InternalName,TypeAsString,Required,MaxLength&$filter=Hidden eq false');
    const selected: ReportingConfigurationSchema['fields'] = {};
    wanted.forEach(name => { const field = fields.find(f => f.InternalName === name); if (field) selected[name] = field; });
    if (wanted.some(name => !selected[name] || selected[name].TypeAsString !== 'Text') || !selected.Title.Required || !selected.IMSubsidiary.Required || !selected.IMBusinessHeadEmail.Required) {
      throw new Error('Reporting Configuration schema has changed. Use the original list and contact the site owner.');
    }
    const mask = await this.json<PermissionMask>(this.base + '/EffectiveBasePermissions');
    return { fields: selected, canRead: permissions(mask).read };
  }
  public async routes(): Promise<ReportingRoute[]> {
    return this.all<ReportingRoute>(this.base + '/items?$select=Id,Title,IMSubsidiary,IMBusinessHeadEmail,IMBusinessHeadName,IMReportingMode,IMLibraryId,IMIntakeFolderPath,Modified&$orderby=Title&$top=200');
  }
  public async route(id: number): Promise<ReportingRoute> {
    const response = await this.request(this.base + '/items(' + id + ')?$select=Id,Title,IMSubsidiary,IMBusinessHeadEmail,IMBusinessHeadName,IMReportingMode,IMLibraryId,IMIntakeFolderPath,Modified');
    const route: ReportingRoute = await response.json();
    route['@odata.etag'] = route['@odata.etag'] || route['odata.etag'] || response.headers.get('ETag') || undefined;
    route.EffectiveBasePermissions = await this.json<PermissionMask>(this.base + '/items(' + id + ')/EffectiveBasePermissions');
    return route;
  }
  public async versions(id: number): Promise<VersionRecord[]> {
    return this.all<VersionRecord>(this.base + '/items(' + id + ')/versions?$expand=CreatedBy&$orderby=VersionId desc');
  }
  public async save(original: ReportingRoute, draft: ReportingRouteDraft): Promise<ReportingRoute> {
    if (this.saving) throw new Error('A save is already in progress.');
    const errors = validateRouteDraft(original,draft);
    if (errors.length) throw new Error(errors.join(' '));
    if (!permissions(original.EffectiveBasePermissions).edit) throw new RegisterError(403,'You do not have permission to edit this route.');
    const etag = original['@odata.etag'] || original['odata.etag'];
    if (!etag) throw new Error('Refresh this route before saving. Its version could not be verified.');
    this.saving = true;
    try {
      const body: Record<string,string> = {};
      if (draft.recipient.trim() !== original.IMBusinessHeadEmail) body.IMBusinessHeadEmail = draft.recipient.trim();
      if (draft.mode !== (original.IMReportingMode || '')) body.IMReportingMode = draft.mode;
      if (!Object.keys(body).length) return original;
      await this.request(this.base + '/items(' + original.Id + ')', {
        headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'OData-Version': '3.0', 'IF-MATCH': etag, 'X-HTTP-Method':'MERGE' },
        body: JSON.stringify(body)
      });
      const saved = await this.route(original.Id);
      if (saved.IMBusinessHeadEmail !== draft.recipient.trim() || saved.IMReportingMode !== draft.mode) throw new Error('SharePoint accepted the change, but readback differs. Refresh and contact the site owner before another edit.');
      return saved;
    } finally { this.saving = false; }
  }
}
