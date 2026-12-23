import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { AssetStatus, assetTypes, IAsset, IAuditEntry, IReferenceData, locations, platforms, statuses, subsidiaries, vendors } from '../components/AssetTypes';

const fields: { [key: string]: string } = { assetId: 'AssetId', assetType: 'AssetType', manufacturer: 'Manufacturer', model: 'Model', serialNumber: 'SerialNumber', deviceId: 'DeviceId', platform: 'Platform', specifications: 'Specifications', assignedTo: 'AssignedTo', assignedEmail: 'AssignedEmail', subsidiary: 'Subsidiary', location: 'Location', department: 'Department', lifecycleStatus: 'LifecycleStatus', receivedDate: 'ReceivedDate', purchaseDate: 'PurchaseDate', returnDate: 'ReturnDate', vendor: 'Vendor', remarks: 'Remarks', sourceWorkbook: 'SourceWorkbook', sourceSheet: 'SourceSheet', sourceRow: 'SourceRow' };

export class AssetService {
  public constructor(
    private client: SPHttpClient,
    private webUrl: string,
    private assetsList: string,
    private auditList: string,
    private referenceList?: string
  ) { }
  public async getAssets(): Promise<IAsset[]> {
    const response: SPHttpClientResponse = await this.client.get(this.url(this.assetsList, "?$select=Id,Title,Modified,Editor/Title," + Object.keys(fields).map(key => fields[key]).join(',') + '&$expand=Editor&$top=5000'), SPHttpClient.configurations.v1);
    if (!response.ok) { throw new Error('Could not load the IT Assets list. Confirm the list has been provisioned and you have access.'); }
    const json: { value: any[] } = await response.json(); return json.value.map(row => this.toAsset(row));
  }
  public async getReferenceData(): Promise<IReferenceData> {
    const defaults: IReferenceData = {
      subsidiaries: [...subsidiaries],
      locations: [...locations],
      assetTypes: [...assetTypes],
      platforms: [...platforms],
      statuses: [...statuses],
      vendors: [...vendors]
    };
    if (!this.referenceList) return defaults;
    try {
      const response = await this.client.get(this.url(this.referenceList, "?$select=Title,ReferenceType,ReferenceValue,IsActive&$filter=IsActive eq 'true' or IsActive eq 'True'&$top=500"), SPHttpClient.configurations.v1);
      if (!response.ok) return defaults;
      const json: { value: any[] } = await response.json();
      if (!json.value || !json.value.length) return defaults;

      const subs: string[] = [];
      const locs: string[] = [];
      const types: string[] = [];
      const plats: string[] = [];
      const stats: AssetStatus[] = [];
      const vends: string[] = [];

      json.value.forEach(row => {
        const type = String(row.ReferenceType || '').trim();
        const val = String(row.ReferenceValue || '').trim();
        if (!val) return;
        if (type === 'Subsidiary' && subs.indexOf(val) < 0) subs.push(val);
        else if (type === 'Location' && locs.indexOf(val) < 0) locs.push(val);
        else if (type === 'AssetType' && types.indexOf(val) < 0) types.push(val);
        else if (type === 'Platform' && plats.indexOf(val) < 0) plats.push(val);
        else if (type === 'LifecycleStatus' && stats.indexOf(val as AssetStatus) < 0) stats.push(val as AssetStatus);
        else if (type === 'Vendor' && vends.indexOf(val) < 0) vends.push(val);
      });

      return {
        subsidiaries: subs.length ? subs.sort() : defaults.subsidiaries,
        locations: locs.length ? locs.sort() : defaults.locations,
        assetTypes: types.length ? types : defaults.assetTypes,
        platforms: plats.length ? plats : defaults.platforms,
        statuses: stats.length ? stats : defaults.statuses,
        vendors: vends.length ? vends.sort() : defaults.vendors
      };
    } catch (_) {
      return defaults;
    }
  }
  public async saveAsset(asset: IAsset, before?: IAsset, knownAssets?: IAsset[]): Promise<IAsset> {
    this.normaliseIdentifiers(asset); this.validate(asset); await this.ensureUnique(asset, knownAssets); const body: any = { Title: asset.assetId || asset.serialNumber || 'Unidentified asset' };
    Object.keys(fields).forEach(key => body[fields[key]] = (asset as any)[key] || null);
    let response: SPHttpClientResponse;
    const ifMatch = asset.etag || '*';
    if (asset.id) response = await this.client.post(this.url(this.assetsList, '(' + asset.id + ')'), SPHttpClient.configurations.v1, { headers: { 'IF-MATCH': ifMatch, 'X-HTTP-Method': 'MERGE', 'Content-Type': 'application/json;odata=nometadata' }, body: JSON.stringify(body) });
    else response = await this.client.post(this.url(this.assetsList), SPHttpClient.configurations.v1, { headers: { 'Content-Type': 'application/json;odata=nometadata' }, body: JSON.stringify(body) });
    if (!response.ok) throw new Error(await this.responseError(response, 'The asset could not be saved.'));
    const saved: IAsset = asset.id ? asset : this.toAsset(await response.json()); await this.writeAudit(saved, asset.id ? 'Updated' : 'Created', asset.id ? this.diff(before as IAsset, asset) : 'New asset added'); return saved;
  }
  public async retireAsset(asset: IAsset, knownAssets?: IAsset[]): Promise<void> { const updated: any = {}; Object.keys(asset).forEach(key => updated[key] = (asset as any)[key]); updated.lifecycleStatus = 'Retired'; await this.saveAsset(updated as IAsset, asset, knownAssets); await this.writeAudit(updated as IAsset, 'Retired', 'Soft-deleted from the active inventory'); }
  public async getAudit(assetId: string): Promise<IAuditEntry[]> {
    const filter: string = encodeURIComponent("AssetId eq '" + assetId.replace(/'/g, "''") + "'"); const response: SPHttpClientResponse = await this.client.get(this.url(this.auditList, '?$select=Id,Title,Action,ChangeSummary,Created,Author/Title&$expand=Author&$filter=' + filter + '&$orderby=Created desc&$top=20'), SPHttpClient.configurations.v1); if (!response.ok) return [];
    const json: { value: any[] } = await response.json(); return json.value.map(row => ({ id: row.Id, action: row.Action || row.Title, summary: row.ChangeSummary || '', created: row.Created, actor: row.Author ? row.Author.Title : 'System' }));
  }
  private async writeAudit(asset: IAsset, action: string, summary: string): Promise<void> { const body: any = { Title: action + ': ' + asset.assetId, AssetId: asset.assetId, Action: action, ChangeSummary: summary || 'No field values changed', AssetSnapshot: JSON.stringify(asset) }; await this.client.post(this.url(this.auditList), SPHttpClient.configurations.v1, { headers: { 'Content-Type': 'application/json;odata=nometadata' }, body: JSON.stringify(body) }); }
  private toAsset(row: any): IAsset {
    const etag = row['@odata.etag'] || (row.__metadata && row.__metadata.etag) || (row['odata.etag']) || undefined;
    const result: any = { id: row.Id, modified: row.Modified, modifiedBy: row.Editor && row.Editor.Title, etag };
    Object.keys(fields).forEach(key => result[key] = row[fields[key]] || '');
    return result as IAsset;
  }
  private url(list: string, suffix: string = ''): string { return this.webUrl + "/_api/web/lists/getbytitle('" + list.replace(/'/g, "''") + "')/items" + suffix; }
  private normaliseIdentifiers(asset: IAsset): void { asset.serialNumber = String(asset.serialNumber || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); if (!asset.id && asset.serialNumber) asset.assetId = 'AST-' + asset.serialNumber; }
  private validate(asset: IAsset): void { if (!asset.assetType || !asset.lifecycleStatus) throw new Error('Asset type and lifecycle status are required.'); if (asset.lifecycleStatus !== 'Needs review' && asset.lifecycleStatus !== 'Unassigned' && (!asset.subsidiary || !asset.location)) throw new Error('Subsidiary and location are required once an asset is confirmed.'); if (['Laptop', 'Desktop', 'Monitor'].indexOf(asset.assetType) >= 0 && asset.lifecycleStatus === 'Active' && (!asset.assignedTo || !asset.assignedEmail)) throw new Error('Choose an assigned user from the verified Entra ID search results.'); }
  private async ensureUnique(asset: IAsset, knownAssets?: IAsset[]): Promise<void> {
    const sameIdentifier = (candidate: IAsset): boolean => {
      if (String(candidate.id || '') === String(asset.id || '')) return false;
      return candidate.assetId === asset.assetId || (!!asset.serialNumber && candidate.serialNumber === asset.serialNumber);
    };
    const localDuplicate = (knownAssets || []).filter(sameIdentifier)[0];
    if (localDuplicate) throw new Error('Duplicate prevented: Asset ID ' + (localDuplicate.assetId || asset.assetId) + ' or serial number ' + (localDuplicate.serialNumber || asset.serialNumber) + ' already exists in the register.');
    // The loaded register is authoritative for normal UI saves. This server check remains
    // for callers without the register in memory, such as future automations.
    if (knownAssets) return;
    const clauses: string[] = ["AssetId eq '" + asset.assetId.replace(/'/g, "''") + "'"];
    if (asset.serialNumber) clauses.push("SerialNumber eq '" + asset.serialNumber.replace(/'/g, "''") + "'");
    const response = await this.client.get(this.url(this.assetsList, '?$select=Id,AssetId,SerialNumber&$filter=' + encodeURIComponent(clauses.join(' or ')) + '&$top=5'), SPHttpClient.configurations.v1);
    if (!response.ok) throw new Error('Could not validate duplicate asset identifiers (HTTP ' + response.status + ').');
    const json: { value: any[] } = await response.json();
    const duplicate = json.value.filter(row => String(row.Id || row.ID || '') !== String(asset.id || ''))[0];
    if (duplicate) throw new Error('Duplicate prevented: Asset ID ' + (duplicate.AssetId || asset.assetId) + ' or serial number ' + (duplicate.SerialNumber || asset.serialNumber) + ' already exists in the register.');
  }
  private async responseError(response: SPHttpClientResponse, fallback: string): Promise<string> {
    let detail = '';
    try { const body: any = await response.json(); detail = String((body && body.error && (body.error.message && (body.error.message.value || body.error.message))) || (body && body['odata.error'] && body['odata.error'].message && body['odata.error'].message.value) || ''); } catch (_) { /* SharePoint sometimes returns an empty error body. */ }
    const status = 'HTTP ' + response.status;
    if (response.status === 401) return status + ': your SharePoint session has expired.';
    if (response.status === 403) return status + ': you do not have permission to update the IT Assets list.';
    if (response.status === 412) return status + ': Concurrency conflict. Another administrator has updated this record since you loaded it. Please reload the asset before saving.';
    return status + ': ' + (detail || fallback);
  }
  private diff(before: IAsset, after: IAsset): string { if (!before) return 'Asset updated'; return Object.keys(fields).filter(key => (before as any)[key] !== (after as any)[key]).map(key => key + ': "' + ((before as any)[key] || '—') + '" → "' + ((after as any)[key] || '—') + '"').join('; '); }
}
