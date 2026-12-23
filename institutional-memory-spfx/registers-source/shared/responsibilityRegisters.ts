import { FieldSchema, FieldValue, Person, RegisterConfiguration, RegisterRecord } from './contracts';
import { draftValues, readableField, sharePointDate, validate } from './registerLogic';

export interface ResponsibilityDefinition {
  key:'ownership'|'handover'; title:string; singular:string; subject:string; status:string; description:string; note:string;
  configuration:RegisterConfiguration; types:Record<string,string>;
  groups:{title:string;fields:string[]}[]; columns:string[];
}
const ownershipTypes={Title:'Text',IMPilotTeam:'Choice',IMPrimaryOwner:'User',IMBackupOwner:'User',IMChampion:'User',IMDepartmentHead:'User',IMOwnershipStatus:'Choice',IMBusinessUnit:'Choice'};
const handoverTypes={Title:'Text',IMPilotTeam:'Choice',IMTransitionType:'Choice',IMManagerSignOff:'Boolean',IMHRSignOff:'Boolean',IMHandoverDocument:'URL',IMCompletionStatus:'Choice',IMDateCompleted:'DateTime',IMBusinessUnit:'Choice'};
export const OWNERSHIP:ResponsibilityDefinition={
  key:'ownership',title:'Ownership Register',singular:'ownership record',subject:'Title',status:'IMOwnershipStatus',
  description:'See who is accountable, who provides cover, and who keeps the documentation current.',
  note:'Primary owners, backups, champions and department heads are separate responsibilities. Recording a person does not change their access or update another register.',
  types:ownershipTypes,configuration:{listId:'1f0acaa9-ae77-5901-9c15-ae09ef209623',fields:Object.keys(ownershipTypes),people:['IMPrimaryOwner','IMBackupOwner','IMChampion','IMDepartmentHead'],types:['Text','Choice','User']},
  groups:[{title:'Process or document',fields:['Title','IMPilotTeam']},{title:'Responsibilities',fields:['IMPrimaryOwner','IMBackupOwner','IMChampion','IMDepartmentHead']},{title:'Recorded status and location',fields:['IMOwnershipStatus','IMBusinessUnit']}],
  columns:['Title','IMPilotTeam','IMPrimaryOwner','IMBackupOwner','IMChampion','IMDepartmentHead','IMOwnershipStatus']
};
export const HANDOVER:ResponsibilityDefinition={
  key:'handover',title:'Handover Checklist Tracker',singular:'handover',subject:'Title',status:'IMCompletionStatus',
  description:'Track a transition, its handover document, and the confirmations recorded by your team.',
  note:'Manager and HR sign-offs are manually recorded confirmations. They do not request approval, sign a document or offboard an account. Completion status and date are set separately.',
  types:handoverTypes,configuration:{listId:'64fc194b-453e-5467-9b0c-875378ec90df',fields:Object.keys(handoverTypes),people:[],types:['Text','Choice','Boolean','URL','DateTime']},
  groups:[{title:'Transition',fields:['Title','IMPilotTeam','IMTransitionType']},{title:'Document and confirmations',fields:['IMHandoverDocument','IMManagerSignOff','IMHRSignOff']},{title:'Recorded completion and location',fields:['IMCompletionStatus','IMDateCompleted','IMBusinessUnit']}],
  columns:['Title','IMPilotTeam','IMTransitionType','IMManagerSignOff','IMHRSignOff','IMCompletionStatus','IMDateCompleted']
};
export function confirmation(value:unknown):boolean|null {
  if(value===true||value===1||value==='1'||typeof value==='string'&&value.toLowerCase()==='true')return true;
  if(value===false||value===0||value==='0'||typeof value==='string'&&value.toLowerCase()==='false')return false;
  return null;
}
export function responsibilityDraft(fields:FieldSchema[],item?:RegisterRecord):Record<string,FieldValue>{
  const values=draftValues(fields,item);
  fields.filter(f=>f.TypeAsString==='Boolean').forEach(f=>{const normalized=confirmation(values[f.InternalName]);values[f.InternalName]=normalized===null&&!item?false:normalized;});
  return values;
}
export function validateResponsibility(fields:FieldSchema[],values:Record<string,FieldValue>):Record<string,string>{
  const errors=validate(fields,values);
  fields.filter(f=>f.TypeAsString==='Boolean').forEach(f=>{const value=values[f.InternalName];if(value!==null&&value!==undefined&&typeof value!=='boolean')errors[f.InternalName]='Choose a recorded confirmation.';});
  return errors;
}
export function responsibilityText(field:FieldSchema,value:unknown):string {
  if(field.TypeAsString==='Boolean'){const flag=confirmation(value);return flag===null?'Not recorded':flag?'Confirmed':'Not confirmed';}
  return readableField(field,value).text;
}
export interface ResponsibilityFilters { search:string;team:string;status:string;transition:string;coverage:string;personField:string;person:string;signoff:string; }
export const EMPTY_RESPONSIBILITY_FILTERS:ResponsibilityFilters={search:'',team:'',status:'',transition:'',coverage:'',personField:'IMPrimaryOwner',person:'',signoff:''};
export function filterResponsibilities(records:RegisterRecord[],filters:ResponsibilityFilters,definition:ResponsibilityDefinition):RegisterRecord[]{
  const query=filters.search.trim().toLocaleLowerCase();
  return records.filter(r=>(!query||definition.configuration.fields.some(key=>{const v=r[key];return String(typeof v==='object'&&v?(v as Person).Title||(v as {Description?:string}).Description||'':v??'').toLocaleLowerCase().includes(query);}))
    &&(!filters.team||r.IMPilotTeam===filters.team)&&(!filters.status||r[definition.status]===filters.status)
    &&(!filters.transition||r.IMTransitionType===filters.transition)
    &&(!filters.coverage||!r[filters.coverage==='primary'?'IMPrimaryOwner':'IMBackupOwner'])
    &&(!filters.person||String((r[filters.personField] as Person|undefined)?.Id)===filters.person)
    &&(!filters.signoff||(filters.signoff==='both'?confirmation(r.IMManagerSignOff)===true&&confirmation(r.IMHRSignOff)===true:confirmation(r[filters.signoff==='manager'?'IMManagerSignOff':'IMHRSignOff'])!==true)));
}
export function sortResponsibilities(records:RegisterRecord[],key:string,descending:boolean,fields:FieldSchema[]):RegisterRecord[]{
  const field=fields.find(f=>f.InternalName===key);
  return records.slice().sort((a,b)=>{
    if(field?.TypeAsString==='DateTime'){
      const left=a[key]?sharePointDate(String(a[key])).getTime():NaN,right=b[key]?sharePointDate(String(b[key])).getTime():NaN;
      if(isNaN(left)||isNaN(right))return isNaN(left)&&isNaN(right)?a.Id-b.Id:isNaN(left)?1:-1;
      return(left-right)*(descending?-1:1)||a.Id-b.Id;
    }
    const text=(record:RegisterRecord):string=>field?responsibilityText(field,record[key]):String(record[key]??'');
    return text(a).localeCompare(text(b),undefined,{numeric:true})*(descending?-1:1)||a.Id-b.Id;
  });
}
