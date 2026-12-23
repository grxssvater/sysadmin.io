import { RegisterConfiguration, RegisterRecord } from './contracts';
import { sharePointDate } from './registerLogic';

export interface SiteAccessRecord extends RegisterRecord {
  IMUserEmail?: string; IMSubsidiary?: string; IMSiteRole?: string; IMIsBusinessHead?: boolean;
  IMSharePointGroups?: string; IMAudienceGroups?: string;
  IMAccessibleLibraries?: string; IMAccessibleFolders?: string;
  IMAccessScope?: string; IMLastAuditDate?: string;
}
export const ACCESS_FIELD_TYPES: Record<string,string> = {
  Title:'Text', IMUserEmail:'Text', IMSubsidiary:'Choice', IMSiteRole:'Choice', IMIsBusinessHead:'Boolean',
  IMSharePointGroups:'Note', IMAudienceGroups:'Note', IMAccessibleLibraries:'Note',
  IMAccessibleFolders:'Note', IMAccessScope:'Choice', IMLastAuditDate:'DateTime'
};
export const SITE_ACCESS_REGISTER: RegisterConfiguration = {
  listId:'a6b9d232-92f3-55e4-b877-ee0660fab439', fields:Object.keys(ACCESS_FIELD_TYPES),
  people:[], types:['Text','Choice','Note','DateTime','Boolean']
};
export interface AccessFilters { search:string; subsidiary:string; role:string; scope:string; audit:string; }
export function recordedRoles(record:SiteAccessRecord):string {
  return [record.IMIsBusinessHead?'Business Head':'',record.IMSiteRole||''].filter(Boolean).join(' · ') || 'Not recorded';
}
export function filterAccess(records:SiteAccessRecord[], filters:AccessFilters):SiteAccessRecord[] {
  const query=filters.search.trim().toLocaleLowerCase();
  return records.filter(record=>(!query || recordedRoles(record).toLocaleLowerCase().includes(query) || SITE_ACCESS_REGISTER.fields.some(key=>String(record[key]||'').toLocaleLowerCase().includes(query)))
    && (!filters.subsidiary || record.IMSubsidiary===filters.subsidiary)
    && (!filters.role || (filters.role==='Business Head' ? record.IMIsBusinessHead===true : record.IMSiteRole===filters.role))
    && (!filters.scope || record.IMAccessScope===filters.scope)
    && (!filters.audit || (filters.audit==='missing' ? !record.IMLastAuditDate : !!record.IMLastAuditDate)));
}
export function sortAccess(records:SiteAccessRecord[], key:string, descending:boolean):SiteAccessRecord[] {
  return records.slice().sort((a,b)=>{
    if(key==='IMLastAuditDate') {
      const left=a.IMLastAuditDate?sharePointDate(a.IMLastAuditDate).getTime():NaN;
      const right=b.IMLastAuditDate?sharePointDate(b.IMLastAuditDate).getTime():NaN;
      if(isNaN(left)||isNaN(right))return isNaN(left)&&isNaN(right)?a.Id-b.Id:isNaN(left)?1:-1;
      return (left-right)*(descending?-1:1)||a.Id-b.Id;
    }
    const left=key==='IMSiteRole'?recordedRoles(a):String(a[key]||'');
    const right=key==='IMSiteRole'?recordedRoles(b):String(b[key]||'');
    return left.localeCompare(right,undefined,{numeric:true})*(descending?-1:1)||a.Id-b.Id;
  });
}
