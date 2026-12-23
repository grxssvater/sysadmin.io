import { SPHttpClient, ISPHttpClientOptions, SPHttpClientResponse } from '@microsoft/sp-http';
import { Attachment, FieldSchema, FieldValue, Person, PeopleSuggestion, ProcessRecord, RegisterConfiguration, RegisterRecord, RegisterSchema, RegisterService, SaveResult, VersionRecord } from './contracts';
import { escapeOData, payload, permissions, RegisterError } from './registerLogic';

export class SharePointRegisterService<T extends RegisterRecord=ProcessRecord> implements RegisterService<T> {
  private readonly base: string;
  private contract: RegisterSchema | undefined;
  private saving: boolean = false;
  public constructor(private readonly client: SPHttpClient, private readonly webUrl: string, private readonly configuration:RegisterConfiguration) {
    this.base = webUrl + "/_api/web/lists(guid'" + configuration.listId + "')";
  }
  private async request(url: string, options?: ISPHttpClientOptions): Promise<SPHttpClientResponse> {
    let response: SPHttpClientResponse;
    try {
      response = options ? await this.client.post(url, SPHttpClient.configurations.v1, options)
        : await this.client.get(url, SPHttpClient.configurations.v1, { headers: { Accept: 'application/json;odata=nometadata', 'OData-Version':'3.0', 'Cache-Control':'no-cache' } });
    } catch {
      throw new RegisterError(0, options ? 'The connection was interrupted. The change may have saved. Refresh the register before trying again.' : 'Cannot reach SharePoint. Check your connection and refresh.');
    }
    if (!response.ok) {
      const correlation = response.headers.get('SPRequestGuid');
      const message = response.status === 412 ? 'This record changed since you opened it. Your entries are kept. Refresh the record and review your changes before saving.'
        : response.status === 403 ? 'You do not have permission for this action. Your entries are kept.'
        : response.status === 401 ? 'Your sign-in has expired. Sign in to SharePoint again, then refresh.'
        : response.status === 404 ? 'This record or attachment is no longer available. Refresh the register.'
        : response.status === 429 || response.status === 503 ? 'SharePoint is busy. Wait a moment, then refresh before retrying a change.'
        : 'SharePoint could not complete the request. Check the field values and attachment names, then refresh before retrying.';
      throw new RegisterError(response.status, message + (correlation ? ' Reference: ' + correlation : ''));
    }
    return response;
  }
  private options(body?: unknown, extra?: Record<string,string>): ISPHttpClientOptions {
    return { headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'OData-Version':'3.0', ...extra }, body: body === undefined ? undefined : JSON.stringify(body) };
  }
  private async json<T>(url: string): Promise<T> { return (await this.request(url)).json(); }
  private async all<T>(url: string): Promise<T[]> {
    const items: T[] = []; const seen = new Set<string>();
    let next: string | undefined = url;
    while (next) {
      const parsed = new URL(next, this.webUrl);
      if (parsed.origin !== new URL(this.webUrl).origin || parsed.pathname.indexOf(new URL(this.webUrl).pathname + '/_api/') !== 0 || seen.has(parsed.href)) {
        throw new Error('SharePoint returned an invalid continuation link.');
      }
      seen.add(parsed.href);
      const result: { value: T[]; '@odata.nextLink'?: string; 'odata.nextLink'?: string } = await this.json(parsed.href);
      if (!Array.isArray(result.value)) throw new Error('Unexpected SharePoint response. Refresh or contact the site owner.');
      items.push(...result.value); next = result['@odata.nextLink'] || result['odata.nextLink'];
    }
    return items;
  }
  public async schema(): Promise<RegisterSchema> {
    const list = await this.json<{ EnableAttachments: boolean; EnableVersioning: boolean; RootFolder: {ServerRelativeUrl:string} }>(this.base + '?$select=EnableAttachments,EnableVersioning,RootFolder/ServerRelativeUrl&$expand=RootFolder');
    const fields = await this.all<FieldSchema>(this.base + '/fields?$filter=Hidden eq false and ReadOnlyField eq false');
    const unexpected = fields.filter(f => f.Required && this.configuration.fields.indexOf(f.InternalName) < 0);
    if (unexpected.length) throw new Error('The register schema has changed. Contact the site owner before editing records.');
    const supported = fields.filter(f => this.configuration.fields.indexOf(f.InternalName) >= 0);
    if (supported.length !== this.configuration.fields.length || supported.some(f => this.configuration.types.indexOf(f.TypeAsString) < 0)) {
      throw new Error('The register fields differ from the approved contract. Contact the site owner.');
    }
    if(supported.some(f=>f.TypeAsString==='Note' && (f.RichText || f.AppendOnly)))throw new Error('The note field format has changed. Use the original register and contact the site owner before editing.');
    // The combined list-metadata response can retain another account's mask
    // after a session switch. Read the permission property explicitly, as for
    // individual records, and never infer write access from schema metadata.
    const mask = await this.json<{High:string;Low:string}>(this.base + '/EffectiveBasePermissions');
    this.contract = { fields: supported, permissions: permissions(mask), attachments: list.EnableAttachments, versions: list.EnableVersioning, rootUrl: list.RootFolder.ServerRelativeUrl };
    return this.contract;
  }
  protected expand(): string {
    const people=this.configuration.people;
    const selected=people.reduce((result:string[],name)=>result.concat([name+'/Id',name+'/Title',name+'/EMail']),[]);
    return '?$select='+['*',...selected,'AttachmentFiles/FileName','AttachmentFiles/ServerRelativeUrl'].join(',')+'&$expand='+[...people,'AttachmentFiles'].join(',');
  }
  public async records(): Promise<T[]> { return this.all(this.base + '/items' + this.expand() + '&$orderby=Id desc&$top=200'); }
  public async record(id: number): Promise<T> {
    const response = await this.request(this.base + '/items(' + id + ')' + this.expand());
    const item: T = await response.json();
    item['@odata.etag'] = item['@odata.etag'] || item['odata.etag'] || response.headers.get('ETag') || undefined;
    // Explicit property read avoids treating list permissions as item permissions.
    const mask = await this.json<{High:string;Low:string}>(this.base + '/items(' + id + ')/EffectiveBasePermissions');
    item.EffectiveBasePermissions = mask;
    return item;
  }
  public async people(query: string): Promise<PeopleSuggestion[]> {
    if (query.trim().length < 2) return [];
    const response = await this.request(this.webUrl + '/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser', this.options({ queryParams: {
      AllowEmailAddresses: true, AllowMultipleEntities: false, AllUrlZones: false, MaximumEntitySuggestions: 10,
      PrincipalSource: 15, PrincipalType: 1, QueryString: query.trim()
    } }));
    const data = await response.json();
    const encoded = data.ClientPeoplePickerSearchUser || data.value || data;
    const results = typeof encoded === 'string' ? JSON.parse(encoded) : encoded;
    if (!Array.isArray(results)) throw new Error('People search is unavailable. Try again.');
    return results.filter(p => p.IsResolved && p.Key).map(p => ({ key: p.Key, text: p.DisplayText, secondaryText: p.EntityData && p.EntityData.Email }));
  }
  public async resolvePerson(person: PeopleSuggestion): Promise<Person> {
    const response = await this.request(this.webUrl + '/_api/web/ensureuser', this.options({ logonName: person.key }));
    const user = await response.json();
    if (!user.Id) throw new Error('This person could not be resolved. Select another person.');
    return { Id: user.Id, Title: user.Title, EMail: user.Email };
  }
  public async save(values: Record<string, FieldValue>, original: T | undefined, files: File[], removed: Attachment[]): Promise<SaveResult<T>> {
    if (this.saving) throw new Error('A save is already in progress.');
    this.saving = true;
    try {
      const schema = this.contract || await this.schema();
      const allowed = original ? permissions(original.EffectiveBasePermissions).edit : schema.permissions.add;
      if (!allowed) throw new RegisterError(403, 'You do not have permission to save this record.');
      const body = payload(schema.fields, values, original);
      let id: number;
      if (original) {
        const etag = original['@odata.etag'] || original['odata.etag'];
        if (!etag) throw new Error('Refresh this record before saving. Its version could not be verified.');
        id = original.Id;
        // Even an attachments-only save validates the original version first.
        await this.request(this.base + '/items(' + id + ')', this.options(body, { 'IF-MATCH': etag, 'X-HTTP-Method': 'MERGE' }));
      } else {
        const response = await this.request(this.base + '/items', this.options(body));
        id = (await response.json()).Id;
        if (!id) throw new Error('The save response was incomplete. Refresh the register before creating another record.');
      }
      const failures: SaveResult<T>['attachmentFailures'] = [];
      for (const attachment of removed) {
        try { await this.request(this.base + '/items(' + id + ")/AttachmentFiles/getByFileName('" + encodeURIComponent(escapeOData(attachment.FileName)) + "')", this.options(undefined, {'X-HTTP-Method':'DELETE'})); }
        catch { failures.push({name:attachment.FileName,operation:'remove'}); }
      }
      for (const file of files) {
        try { await this.request(this.base + '/items(' + id + ")/AttachmentFiles/add(FileName='" + encodeURIComponent(escapeOData(file.name)) + "')", {headers:{Accept:'application/json;odata=nometadata','Content-Type':'application/octet-stream','OData-Version':'3.0'},body:await file.arrayBuffer()}); }
        catch { failures.push({name:file.name,operation:'add'}); }
      }
      let saved: T;
      try { saved = await this.record(id); }
      catch { saved = { ...values, Id:id, Title:String(values.Title || '') } as unknown as T; }
      return {record:saved,attachmentFailures:failures};
    } finally { this.saving = false; }
  }
  public async versions(id: number): Promise<VersionRecord[]> { return this.all(this.base + '/items(' + id + ')/versions?$expand=CreatedBy&$orderby=VersionId desc'); }
  public async recycle(item: T): Promise<void> {
    if (!permissions(item.EffectiveBasePermissions).remove) throw new RegisterError(403, 'You do not have permission to recycle this record.');
    const fresh = await this.record(item.Id);
    const etag = item['@odata.etag'] || item['odata.etag'];
    if (!etag || etag !== fresh['@odata.etag']) throw new RegisterError(412, 'This record changed. Refresh it before recycling.');
    await this.request(this.base + '/items(' + item.Id + ')/recycle()', this.options(undefined, {'IF-MATCH':etag}));
  }
}
