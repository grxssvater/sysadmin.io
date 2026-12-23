import { MSGraphClientFactory, MSGraphClientV3, SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface IDirectoryUser { id: string; displayName: string; email: string; }

export class UserDirectoryService {
  private cachedDirectoryUsers?: IDirectoryUser[];
  public constructor(
    private graphFactory: MSGraphClientFactory,
    private spHttpClient: SPHttpClient,
    private webUrl: string,
    private directoryCacheList: string
  ) { }

  public async search(query: string): Promise<IDirectoryUser[]> {
    const term = String(query || '').trim().replace(/'/g, "''");
    if (term.length < 2) return [];
    const errors: string[] = [];
    let lookupSucceeded = false;
    try {
      const users = await this.searchWithSharePointPeoplePicker(term);
      lookupSucceeded = true;
      if (users.length) return users;
    } catch (error) {
      errors.push(this.errorMessage(error));
    }
    // The SharePoint people picker is the authoritative interactive source.
    // The cache only keeps the experience resilient when that endpoint returns
    // no tenant-wide suggestions for a valid account.
    try {
      const users = await this.searchWithDirectoryCache(term);
      lookupSucceeded = true;
      if (users.length) return users;
    } catch (error) {
      errors.push(this.errorMessage(error));
    }
    try {
      const users = await this.searchWithGraph(term);
      lookupSucceeded = true;
      if (users.length) return users;
    } catch (error) {
      errors.push(this.errorMessage(error));
    }
    try {
      const users = await this.searchWithSiteUsers(term);
      lookupSucceeded = true;
      if (users.length) return users;
    } catch (error) {
      errors.push(this.errorMessage(error));
    }
    // An empty result is a valid response, but only after every available
    // source has had a chance to find the account.
    if (lookupSucceeded) return [];
    throw new Error('Directory lookup failed: ' + errors.join(' | '));
  }

  private async searchWithSharePointPeoplePicker(term: string): Promise<IDirectoryUser[]> {
    const response: SPHttpClientResponse = await this.spHttpClient.post(
      this.webUrl + '/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser',
      SPHttpClient.configurations.v1,
      {
        headers: { 'Accept': 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose' },
        body: JSON.stringify({
          queryParams: {
            '__metadata': { type: 'SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters' },
            AllowEmailAddresses: true,
            AllowMultipleEntities: false,
            // Search every zone. Restricting this to the current URL zone can
            // make valid Entra users invisible from otherwise healthy sites.
            AllUrlZones: true,
            MaximumEntitySuggestions: 12,
            PrincipalSource: 15,
            PrincipalType: 1,
            QueryString: term,
            SharePointGroupID: 0,
            Url: this.webUrl
          }
        })
      }
    );
    if (!response.ok) throw new Error('SharePoint people picker lookup failed.');
    const json: { d?: { ClientPeoplePickerSearchUser?: string } } = await response.json();
    const results: any[] = JSON.parse((json.d && json.d.ClientPeoplePickerSearchUser) || '[]');
    return results
      .map(result => {
        const entity = result.EntityData || {};
        const key = String(result.Key || '');
        // Tenant people-picker responses are not consistent: some valid Entra
        // users have a SIP address or claims key but no Email property.
        const claimEmail = (key.match(/\|([^|@\s]+@[^|\s]+)$/) || [])[1] || '';
        return {
          id: String(entity.ObjectId || entity.SIPAddress || key || ''),
          displayName: String(result.DisplayText || entity.Title || ''),
          email: String(entity.Email || entity.SIPAddress || claimEmail)
        };
      })
      .filter(user => user.displayName && user.email)
      .filter((user, index, users) => users.findIndex(candidate => candidate.email.toLowerCase() === user.email.toLowerCase()) === index);
  }

  private async searchWithDirectoryCache(term: string): Promise<IDirectoryUser[]> {
    if (!this.cachedDirectoryUsers) {
      const response = await this.spHttpClient.get(
        this.webUrl + "/_api/web/lists/getbytitle('" + this.directoryCacheList.replace(/'/g, "''") + "')/items?$select=Id,Title,UserPrincipalName,ObjectId,AccountEnabled&$top=5000",
        SPHttpClient.configurations.v1,
        { headers: { Accept: 'application/json;odata=nometadata' } }
      );
      if (!response.ok) throw new Error('Directory cache lookup failed (' + response.status + ').');
      const json: { value?: any[] } = await response.json();
      this.cachedDirectoryUsers = this.normaliseUsers((json.value || [])
        .filter(user => user.AccountEnabled !== false)
        .map(user => ({
          id: user.EntraObjectId || user.ObjectId || user.Id,
          displayName: user.Title,
          mail: user.Email || user.UserPrincipalName,
          userPrincipalName: user.UserPrincipalName
        })));
    }
    const query = term.toLowerCase();
    return this.cachedDirectoryUsers.filter(user =>
      user.displayName.toLowerCase().indexOf(query) === 0 ||
      user.email.toLowerCase().indexOf(query) === 0
    ).slice(0, 12);
  }

  private async searchWithGraph(term: string): Promise<IDirectoryUser[]> {
    const client: MSGraphClientV3 = await this.graphFactory.getClient('3');
    // $search is directory-wide (unlike the SharePoint people picker, which
    // can be limited to site-known users). It also avoids unreliable compound
    // OData filters against nullable mail properties.
    const searchTerm = term.replace(/"/g, '\\"');
    const response: { value?: any[] } = await client.api('/users')
      .header('ConsistencyLevel', 'eventual')
      .query({
        '$search': '"displayName:' + searchTerm + '" OR "mail:' + searchTerm + '" OR "userPrincipalName:' + searchTerm + '"',
        '$count': 'true',
        '$select': 'id,displayName,mail,userPrincipalName',
        '$top': '12'
      })
      .get();
    const matches = this.normaliseUsers(response.value || []);
    if (matches.length) return matches;

    // Some tenants do not index every active account promptly for $search.
    // Use a deterministic prefix query before reporting an empty directory.
    const filter = "startsWith(displayName,'" + term + "') or startsWith(mail,'" + term + "') or startsWith(userPrincipalName,'" + term + "')";
    const prefixResponse: { value?: any[] } = await client.api('/users')
      .select('id,displayName,mail,userPrincipalName')
      .filter(filter)
      .top(12)
      .get();
    return this.normaliseUsers(prefixResponse.value || []);
  }

  private async searchWithSiteUsers(term: string): Promise<IDirectoryUser[]> {
    const escaped = term.replace(/'/g, "''");
    const query = "?$select=Id,Title,Email,UserPrincipalName&$filter=startswith(Title,'" + escaped + "') or startswith(Email,'" + escaped + "') or startswith(UserPrincipalName,'" + escaped + "')&$top=12";
    const response = await this.spHttpClient.get(
      this.webUrl + '/_api/web/siteusers' + query,
      SPHttpClient.configurations.v1,
      { headers: { Accept: 'application/json;odata=nometadata' } }
    );
    if (!response.ok) throw new Error('SharePoint site-user lookup failed (' + response.status + ').');
    const json: { value?: any[] } = await response.json();
    return this.normaliseUsers((json.value || []).map(user => ({
      id: user.Id,
      displayName: user.Title,
      mail: user.Email,
      userPrincipalName: user.UserPrincipalName
    })));
  }

  private normaliseUsers(users: any[]): IDirectoryUser[] {
    return users
      .filter(user => user.displayName && (user.mail || user.userPrincipalName))
      .map(user => ({ id: user.id, displayName: user.displayName, email: user.mail || user.userPrincipalName }));
  }

  private errorMessage(error: unknown): string {
    return error instanceof Error ? error.message : 'Unknown directory lookup error.';
  }
}
