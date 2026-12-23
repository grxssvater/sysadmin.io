import { FieldSchema, FieldValue, Permissions, PermissionMask, ProcessRecord, RegisterRecord } from './contracts';

export function permissions(mask?: PermissionMask): Permissions {
  // SharePoint SPBasePermissions low-word bits: ViewListItems, AddListItems,
  // EditListItems, DeleteListItems, ViewVersions. Missing permissions fail closed.
  const low = mask ? Number(mask.Low) : 0;
  return { read: !!(low & 1), add: !!(low & 2), edit: !!(low & 4), remove: !!(low & 8), versions: !!(low & 64) };
}
export function escapeOData(value: string): string { return value.replace(/'/g, "''"); }
export function safeLink(value: string): string | undefined {
  try { const url = new URL(value); return ['https:', 'http:'].indexOf(url.protocol) >= 0 ? url.href : undefined; }
  catch { return undefined; }
}
export function readableField(field: FieldSchema, value: unknown): {text:string;url?:string} {
  if(value===null || value===undefined || value==='')return {text:'Not set'};
  if(field.TypeAsString==='User') {
    if(typeof value==='string')return {text:value};
    const person=value as {Title?:string;LookupValue?:string;DisplayName?:string;Email?:string;EMail?:string};
    return {text:person.Title || person.LookupValue || person.DisplayName || person.EMail || person.Email || 'Person unavailable'};
  }
  if(field.TypeAsString==='DateTime')return {text:watLabel(String(value))};
  if(field.TypeAsString==='URL') {
    const link=value as {Url?:string;Description?:string};const url=link.Url && safeLink(link.Url);
    return url?{text:link.Description || link.Url!,url}:{text:'Link unavailable'};
  }
  return {text:typeof value==='object'?'Value unavailable':String(value)};
}
export function sharePointDate(value: string): Date {
  // SharePoint versions omit the UTC suffix; item Created includes it. Treat
  // both as UTC rather than interpreting version times in the viewer's zone.
  return new Date(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?$/.test(value) ? value+'Z' : value);
}
export function toWatInput(value?: string): string {
  if (!value || isNaN(sharePointDate(value).getTime())) return '';
  return new Date(sharePointDate(value).getTime() + 3600000).toISOString().slice(0,16);
}
export function fromWatInput(value: string): string | null {
  if (!value) return null;
  const date = new Date(value + '+01:00');
  if (isNaN(date.getTime())) throw new Error('Enter a valid review date and time.');
  return date.toISOString();
}
export function watLabel(value?: string): string {
  return !value || isNaN(sharePointDate(value).getTime()) ? 'Not set' : new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Africa/Lagos', day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit'
  }).format(sharePointDate(value)) + ' WAT';
}
export function draftValues(fields: FieldSchema[], item?: RegisterRecord): Record<string, FieldValue> {
  const values: Record<string, FieldValue> = {};
  fields.forEach(f => {
    const value = item ? item[f.InternalName] : f.DefaultValue;
    values[f.InternalName] = value === undefined || value === '' ? null : value as FieldValue;
  });
  return values;
}
export function validate(fields: FieldSchema[], values: Record<string, FieldValue>): Record<string, string> {
  const errors: Record<string,string> = {};
  fields.forEach(f => {
    const value = values[f.InternalName];
    if (f.Required && (value === null || value === undefined || typeof value === 'string' && !value.trim())) {
      errors[f.InternalName] = f.Title + ' is required.';
    } else if (typeof value === 'string' && f.MaxLength && value.length > f.MaxLength) {
      errors[f.InternalName] = 'Use ' + f.MaxLength + ' characters or fewer.';
    } else if (value && f.TypeAsString === 'Choice' && (!f.Choices || f.Choices.indexOf(String(value)) < 0)) {
      errors[f.InternalName] = 'Choose a value available in the register.';
    } else if (value && f.TypeAsString === 'URL' && !safeLink((value as {Url:string}).Url)) {
      errors[f.InternalName] = 'Enter a full http or https address.';
    } else if (value && f.TypeAsString === 'User' && !(value as {Id:number}).Id) {
      errors[f.InternalName] = 'Select a resolved person.';
    } else if (value && f.TypeAsString === 'DateTime' && isNaN(Date.parse(String(value)))) {
      errors[f.InternalName] = 'Enter a valid date and time.';
    }
  });
  return errors;
}
export function payload(fields: FieldSchema[], values: Record<string, FieldValue>, original?: RegisterRecord): Record<string, unknown> {
  const errors = validate(fields, values);
  if (Object.keys(errors).length) throw new Error('Complete the highlighted fields.');
  const result: Record<string,unknown> = {};
  fields.forEach(f => {
    const value = values[f.InternalName] === undefined ? null : values[f.InternalName];
    const old = original && original[f.InternalName] !== undefined ? original[f.InternalName] : null;
    if (original && JSON.stringify(value) === JSON.stringify(old)) return;
    if (f.TypeAsString === 'User') result[f.InternalName + 'Id'] = value ? (value as {Id:number}).Id : null;
    else result[f.InternalName] = value;
  });
  return result;
}
export interface Filters { search: string; team: string; tier: string; status: string; owner: string; }
export function filterRecords(records: ProcessRecord[], filters: Filters): ProcessRecord[] {
  const search = filters.search.trim().toLocaleLowerCase();
  return records.filter(r => (!search || [r.Title,r.IMPilotTeam,r.IMProcessOwner && r.IMProcessOwner.Title]
    .some(v => String(v || '').toLocaleLowerCase().indexOf(search) >= 0))
    && (!filters.team || r.IMPilotTeam === filters.team) && (!filters.tier || r.IMProcessTier === filters.tier)
    && (!filters.status || r.IMStatus === filters.status) && (!filters.owner || String(r.IMProcessOwner && r.IMProcessOwner.Id) === filters.owner));
}
export function errorText(error: unknown): string {
  return error instanceof Error ? error.message : 'The request could not be completed. Refresh and try again.';
}
export class RegisterError extends Error {
  public constructor(public readonly status: number, message: string) { super(message); this.name = 'RegisterError'; }
}
