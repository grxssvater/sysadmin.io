import { KeyManRiskRecord, RegisterConfiguration } from './contracts';

export const KEY_MAN_RISK: RegisterConfiguration = {
  listId:'7146c6e7-6ee4-552b-88e3-e21356b95bb8',
  fields:['Title','IMCriticalRolePerson','IMPilotTeam','IMRelatedProcess','IMDependencyLevel','IMImpactIfUnavailable','IMBackupOwner','IMMitigationPlan','IMRiskRating','IMStatus','IMBusinessUnit'],
  people:['IMBackupOwner'], types:['Text','Choice','User','Note']
};
export interface RiskFilters { search:string;team:string;dependency:string;rating:string;status:string;owner:string; }
export function filterRisks(records:KeyManRiskRecord[],filters:RiskFilters):KeyManRiskRecord[] {
  const query=filters.search.trim().toLocaleLowerCase();
  return records.filter(r=>(!query || [r.Title,r.IMCriticalRolePerson,r.IMPilotTeam,r.IMRelatedProcess,r.IMBackupOwner?.Title,r.IMImpactIfUnavailable,r.IMMitigationPlan]
    .some(value=>String(value||'').toLocaleLowerCase().indexOf(query)>=0))
    && (!filters.team || r.IMPilotTeam===filters.team)
    && (!filters.dependency || r.IMDependencyLevel===filters.dependency)
    && (!filters.rating || r.IMRiskRating===filters.rating)
    && (!filters.status || r.IMStatus===filters.status)
    && (!filters.owner || String(r.IMBackupOwner?.Id)===filters.owner));
}
