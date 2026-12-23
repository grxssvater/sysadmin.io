import { DecisionRecord, RegisterConfiguration } from './contracts';
import { sharePointDate } from './registerLogic';

export const DECISION_FIELD_TYPES:Record<string,string>={
  Title:'Text',IMPilotTeam:'Choice',IMDecisionCategory:'Choice',IMDecisionDate:'DateTime',
  IMDecisionOwner:'User',IMApprover:'User',IMRationaleSummary:'Note',IMLinkedDocument:'URL',
  IMClassification:'Choice',IMStatus:'Choice',IMBusinessUnit:'Choice'
};
export const DECISION_REGISTER:RegisterConfiguration={
  listId:'c3dd6da4-1d41-5cc2-8ebc-b3fcdd8252e7',fields:Object.keys(DECISION_FIELD_TYPES),
  people:['IMDecisionOwner','IMApprover'],types:['Text','Choice','DateTime','User','Note','URL']
};
export interface DecisionFilters {search:string;team:string;category:string;status:string;classification:string;owner:string;approver:string;}
export function filterDecisions(records:DecisionRecord[],filters:DecisionFilters):DecisionRecord[]{
  const query=filters.search.trim().toLocaleLowerCase();
  return records.filter(r=>(!query || [r.Title,r.IMPilotTeam,r.IMDecisionCategory,r.IMDecisionOwner?.Title,r.IMApprover?.Title,r.IMRationaleSummary,r.IMLinkedDocument?.Description]
    .some(value=>String(value||'').toLocaleLowerCase().indexOf(query)>=0))
    &&(!filters.team || r.IMPilotTeam===filters.team)&&(!filters.category || r.IMDecisionCategory===filters.category)
    &&(!filters.status || r.IMStatus===filters.status)&&(!filters.classification || r.IMClassification===filters.classification)
    &&(!filters.owner || String(r.IMDecisionOwner?.Id)===filters.owner)&&(!filters.approver || String(r.IMApprover?.Id)===filters.approver));
}
export function sortDecisions(records:DecisionRecord[],key:string,descending:boolean):DecisionRecord[]{
  return records.slice().sort((a,b)=>{
    if(key==='IMDecisionDate'){
      const left=a.IMDecisionDate?sharePointDate(a.IMDecisionDate).getTime():NaN;
      const right=b.IMDecisionDate?sharePointDate(b.IMDecisionDate).getTime():NaN;
      if(isNaN(left)||isNaN(right))return isNaN(left)&&isNaN(right)?0:isNaN(left)?1:-1;
      return (left-right)*(descending?-1:1);
    }
    const value=(item:DecisionRecord):string=>key==='IMDecisionOwner'?item.IMDecisionOwner?.Title||'':key==='IMApprover'?item.IMApprover?.Title||'':String(item[key]||'');
    return value(a).localeCompare(value(b),undefined,{numeric:true})*(descending?-1:1);
  });
}
