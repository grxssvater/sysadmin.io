export interface IConfigItem {
  Title: string;
  IMLibraryId: string;
  IMIntakeFolderPath: string;
  IMReportingMode: string;
}

export interface IFile { Id: number; Created: string; FSObjType: number; }
export interface IRow { name: string; libraryToday: number; intakeToday: number; libraryWeek: number; intakeWeek: number; allFiles: number; }
interface IListResponse<T> { value: T[]; '@odata.nextLink'?: string; 'odata.nextLink'?: string; }
export interface IResponse { ok: boolean; status: number; json(): Promise<unknown>; }
export type FetchPage = (url: string) => Promise<IResponse>;

export const INTAKE_LIST_ID = '00000000-0000-0000-0000-000000000000'; // Demo placeholder
const DAY_MS = 24 * 60 * 60 * 1000;
const escapeOData = (value: string): string => value.replace(/'/g, "''");

export function reportingWindows(now: Date): { today: Date; week: Date } {
  const wat = new Date(now.getTime() + 60 * 60 * 1000);
  const today = new Date(Date.UTC(wat.getUTCFullYear(), wat.getUTCMonth(), wat.getUTCDate()) - 60 * 60 * 1000);
  return { today, week: new Date(today.getTime() - 7 * DAY_MS) };
}

export function serverRelativeIntakePath(webUrl: string, configured: string): string {
  const web = new URL(webUrl);
  const site = decodeURIComponent(web.pathname).replace(/\/+$/, '');
  let path = configured.trim();
  if (/^https?:\/\//i.test(path)) {
    const absolute = new URL(path);
    if (absolute.origin !== web.origin) throw new Error('The configured intake folder is outside this SharePoint site.');
    path = decodeURIComponent(absolute.pathname);
  }
  path = '/' + path.replace(/^\/+|\/+$/g, '');
  if (path === '/' || path.split('/').some(part => part === '.' || part === '..')) {
    throw new Error('The configured intake folder path is invalid.');
  }
  if (site && path.toLowerCase().indexOf(site.toLowerCase() + '/') === 0) return path;
  if (/^\/(sites|teams)\//i.test(path)) throw new Error('The configured intake folder is outside this SharePoint site.');
  return site + path;
}

export function intakeItemsUrl(webUrl: string, configured: string): string {
  const folder = escapeOData(serverRelativeIntakePath(webUrl, configured));
  // The slash boundary includes descendants without matching sibling subsidiaries.
  const filter = `FSObjType eq 0 and (FileDirRef eq '${folder}' or startswith(FileDirRef,'${folder}/'))`;
  return `${webUrl}/_api/web/lists(guid'${INTAKE_LIST_ID}')/items?$select=Id,Created,FSObjType&$filter=${encodeURIComponent(filter)}&$top=5000`;
}

export async function getAll<T>(url: string, fetchPage: FetchPage): Promise<T[]> {
  const results: T[] = [];
  const visited: { [url: string]: boolean } = {};
  let next: string | undefined = url;
  while (next) {
    if (visited[next]) throw new Error('SharePoint returned a repeated results page. Refresh to retry.');
    visited[next] = true;
    const response = await fetchPage(next);
    if (!response.ok) throw new Error(`SharePoint returned ${response.status} while loading dashboard data.`);
    const body = await response.json() as IListResponse<T>;
    if (!body || !Array.isArray(body.value)) throw new Error('SharePoint returned an invalid results page. Refresh to retry.');
    results.push(...body.value);
    const continuation = body['@odata.nextLink'] || body['odata.nextLink'];
    next = continuation ? new URL(continuation, next).href : undefined;
    if (next && new URL(next).origin !== new URL(url).origin) throw new Error('SharePoint returned an invalid continuation address.');
  }
  return results;
}

export function countRow(name: string, libraryItems: IFile[], intakeItems: IFile[], now: Date): IRow {
  const library = libraryItems.filter(file => file.FSObjType === 0);
  const intake = intakeItems.filter(file => file.FSObjType === 0);
  const { today, week } = reportingWindows(now);
  const within = (file: IFile, start: Date): boolean => {
    const time = new Date(file.Created).getTime();
    return time >= start.getTime() && time <= now.getTime();
  };
  return {
    name,
    libraryToday: library.filter(file => within(file, today)).length,
    intakeToday: intake.filter(file => within(file, today)).length,
    libraryWeek: library.filter(file => within(file, week)).length,
    intakeWeek: intake.filter(file => within(file, week)).length,
    allFiles: library.length + intake.length
  };
}

export async function loadDashboardRows(webUrl: string, title: string, fetchPage: FetchPage, now: Date = new Date()): Promise<IRow[]> {
  const configUrl = `${webUrl}/_api/web/lists/getbytitle('${escapeOData(title)}')/items?$select=Title,IMLibraryId,IMIntakeFolderPath,IMReportingMode&$filter=${encodeURIComponent("IMReportingMode eq 'Production'")}&$orderby=Title&$top=5000`;
  const config = await getAll<IConfigItem>(configUrl, fetchPage);
  return Promise.all(config.filter(item => item.IMReportingMode === 'Production').map(async item => {
    if (!item.Title || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(item.IMLibraryId) || !item.IMIntakeFolderPath) {
      throw new Error('A subsidiary reporting configuration is incomplete. Ask a site owner to review it.');
    }
    const libraryUrl = `${webUrl}/_api/web/lists(guid'${item.IMLibraryId}')/items?$select=Id,Created,FSObjType&$filter=FSObjType%20eq%200&$top=5000`;
    const [library, intake] = await Promise.all([
      getAll<IFile>(libraryUrl, fetchPage),
      getAll<IFile>(intakeItemsUrl(webUrl, item.IMIntakeFolderPath), fetchPage)
    ]);
    return countRow(item.Title, library, intake, now);
  }));
}
