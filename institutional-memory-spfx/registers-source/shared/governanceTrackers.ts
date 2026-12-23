import { FieldSchema, FieldValue, Person, RegisterConfiguration, RegisterRecord } from './contracts';
import { draftValues, readableField, sharePointDate, validate } from './registerLogic';

export interface TrackerDefinition {
  key:'compliance'|'escalation'; title:string; singular:string; subject:string; status:string; description:string; note:string;
  configuration:RegisterConfiguration; types:Record<string,string>; groups:{title:string;fields:string[]}[];columns:string[];
}
const complianceTypes={Title:'Text',IMBusinessUnit:'Choice',IMPilotTeam:'Choice',IMReportingPeriod:'Text',IMDocumentationChampion:'User',IMRequiredDocuments:'Number',IMUploadedDocuments:'Number',IMCompletionPercent:'Number',IMMissingItems:'Note',IMMetadataComplete:'Boolean',IMReviewComplete:'Boolean',IMEscalationLevel:'Choice',IMStatus:'Choice'};
const escalationTypes={Title:'Text',IMPilotTeam:'Choice',IMBusinessUnit:'Choice',IMTrigger:'Note',IMOwner:'User',IMEscalatedTo:'User',IMDueDate:'DateTime',IMEscalationLevel:'Choice',IMResolutionStatus:'Choice'};
export const COMPLIANCE:TrackerDefinition={key:'compliance',title:'Compliance / Adoption Tracker',singular:'tracking record',subject:'Title',status:'IMStatus',
  description:'Follow the documents your team is expected to provide, what is still missing, and what needs review.',
  note:'Document counts, completion percentage, status and review checks are recorded by a person. This page does not calculate or approve them.',
  types:complianceTypes,configuration:{listId:'100b97c8-803d-5d4a-8867-de3e779f1137',fields:Object.keys(complianceTypes),people:['IMDocumentationChampion'],types:['Text','Choice','User','Number','Note','Boolean']},
  groups:[{title:'Reporting period and teams',fields:['Title','IMBusinessUnit','IMPilotTeam','IMReportingPeriod']},{title:'Documents and review',fields:['IMRequiredDocuments','IMUploadedDocuments','IMCompletionPercent','IMMissingItems','IMMetadataComplete','IMReviewComplete']},{title:'Responsibility and follow-up',fields:['IMDocumentationChampion','IMStatus','IMEscalationLevel']}],
  columns:['Title','IMBusinessUnit','IMPilotTeam','IMReportingPeriod','IMRequiredDocuments','IMUploadedDocuments','IMCompletionPercent','IMStatus','IMEscalationLevel']};
export const ESCALATION:TrackerDefinition={key:'escalation',title:'Escalation Log',singular:'issue',subject:'Title',status:'IMResolutionStatus',
  description:'Keep track of an unresolved issue, the people following it up, and the date by which it needs attention.',
  note:'A named owner, escalation level or resolution status records what the team has agreed. It does not notify someone or close a related task automatically.',
  types:escalationTypes,configuration:{listId:'bef9c712-faec-54f0-8bd4-b8b6cd344ff2',fields:Object.keys(escalationTypes),people:['IMOwner','IMEscalatedTo'],types:['Text','Choice','Note','User','DateTime']},
  groups:[{title:'Issue and team',fields:['Title','IMPilotTeam','IMBusinessUnit','IMTrigger']},{title:'Responsibility and timing',fields:['IMOwner','IMEscalatedTo','IMDueDate','IMEscalationLevel']},{title:'Recorded outcome',fields:['IMResolutionStatus']}],
  columns:['Title','IMPilotTeam','IMOwner','IMEscalatedTo','IMDueDate','IMEscalationLevel','IMResolutionStatus']};
export const trackerLabel=(definition:TrackerDefinition,field:FieldSchema):string=>definition.key==='escalation'&&field.InternalName==='Title'?'Issue':definition.key==='compliance'&&field.InternalName==='IMBusinessUnit'?'Reporting business unit':definition.key==='compliance'&&field.InternalName==='IMPilotTeam'?'Operating team':field.Title;
export function trackerDraft(fields:FieldSchema[],item?:RegisterRecord):Record<string,FieldValue>{
  const values=draftValues(fields,item);
  fields.filter(f=>f.TypeAsString==='Boolean').forEach(f=>{const v=values[f.InternalName];values[f.InternalName]=v===null&&!item?false:v===true||v===1||v==='1'||v==='true'?true:v===false||v===0||v==='0'||v==='false'?false:null;});
  return values;
}
export function validateTracker(fields:FieldSchema[],values:Record<string,FieldValue>,definition:TrackerDefinition):Record<string,string>{
  const errors=validate(fields,values);
  fields.filter(f=>f.TypeAsString==='Number').forEach(f=>{const v=values[f.InternalName];if(v!==null&&v!==undefined&&(typeof v!=='number'||!Number.isFinite(v)))errors[f.InternalName]='Enter a valid number.';});
  fields.filter(f=>f.TypeAsString==='Boolean').forEach(f=>{const v=values[f.InternalName];if(v!==null&&v!==undefined&&typeof v!=='boolean')errors[f.InternalName]='Choose Yes, No or Not recorded.';});
  return errors;
}
export function trackerText(field:FieldSchema,value:unknown):string{
  if(field.TypeAsString==='Boolean')return value===null||value===undefined?'Not recorded':value===true||value===1||value==='1'||value==='true'?'Yes':'No';
  return readableField(field,value).text;
}
export interface TrackerFilters {search:string;team:string;status:string;level:string;attention:boolean;owner:string;}
export const EMPTY_TRACKER_FILTERS:TrackerFilters={search:'',team:'',status:'',level:'',attention:false,owner:''};
export function filterTrackers(records:RegisterRecord[],filters:TrackerFilters,definition:TrackerDefinition,now:Date=new Date()):RegisterRecord[]{
  const q=filters.search.trim().toLocaleLowerCase();return records.filter(r=>(!q||definition.configuration.fields.some(key=>{const v=r[key];return String(typeof v==='object'&&v?(v as Person).Title||'':v??'').toLocaleLowerCase().includes(q)}))
    &&(!filters.team||r.IMPilotTeam===filters.team)&&(!filters.status||r[definition.status]===filters.status)
    &&(!filters.level||r.IMEscalationLevel===filters.level)&&(!filters.owner||String((r[definition.key==='compliance'?'IMDocumentationChampion':'IMOwner'] as Person|undefined)?.Id)===filters.owner)
    &&(!filters.attention||(definition.key==='compliance'?!!r.IMMissingItems||r.IMStatus==='Overdue'||r.IMEscalationLevel&&r.IMEscalationLevel!=='None':r.IMResolutionStatus!=='Complete'&&!!r.IMDueDate&&sharePointDate(String(r.IMDueDate)).getTime()<now.getTime())));
}
export function sortTrackers(records:RegisterRecord[],key:string,descending:boolean,fields:FieldSchema[]):RegisterRecord[]{
  const f=fields.find(x=>x.InternalName===key);return records.slice().sort((a,b)=>{
    if(f?.TypeAsString==='DateTime'){
      const x=a[key]?sharePointDate(String(a[key])).getTime():NaN,y=b[key]?sharePointDate(String(b[key])).getTime():NaN;
      if(isNaN(x)||isNaN(y))return isNaN(x)&&isNaN(y)?a.Id-b.Id:isNaN(x)?1:-1;
      return(x-y)*(descending?-1:1)||a.Id-b.Id;
    }
    const x=f?trackerText(f,a[key]):String(a[key]??''),y=f?trackerText(f,b[key]):String(b[key]??'');return x.localeCompare(y,undefined,{numeric:true})*(descending?-1:1)||a.Id-b.Id;
  });
}
