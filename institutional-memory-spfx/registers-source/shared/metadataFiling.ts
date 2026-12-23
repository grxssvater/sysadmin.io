import { Person, RegisterConfiguration, RegisterRecord } from './contracts';
import { sharePointDate } from './registerLogic';
import { INTEGRATION_FIELD_TYPES } from './metadataIntegration';

export interface MetadataRecord extends RegisterRecord {
 IMFileName:string;IMFileIdentifier:string;IMBusinessUnit?:string;IMDocumentType?:string;
 IMMetadataReviewStatus?:string;IMFlowProcessingStatus?:string;IMClassification?:string;
 IMDocumentationChampion?:Person;IMProcessOwner?:Person;IMReviewDueDate?:string;
}
export const METADATA_FIELD_TYPES:Record<string,string>={
 Title:'Text',IMFileName:'Text',IMFileIdentifier:'Text',IMFileItemID:'Number',IMFileLink:'URL',IMSourceLibrary:'Text',IMSourceIntakeFolder:'Text',
 IMBusinessUnit:'Choice',IMDepartment:'Text',IMDocumentType:'Choice',IMProcessName:'Text',IMProcessTier:'Choice',IMClassification:'Choice',
 IMProcessOwner:'User',IMBackupOwner:'User',IMDocumentationChampion:'User',IMMetadataConfirmedBy:'User',
 IMApprovalStatus:'Choice',IMMetadataReviewStatus:'Choice',IMMetadataConfirmedDate:'DateTime',IMReviewDueDate:'DateTime',IMCorrectionNotes:'Note',
 IMTargetLibrary:'Choice',IMTargetFolderPath:'Text',IMFlowProcessingStatus:'Choice',IMLastFlowRunTime:'DateTime',IMFlowErrorDetails:'Note',...INTEGRATION_FIELD_TYPES
};
export const METADATA_REGISTER:RegisterConfiguration={listId:'f85a2cb1-6211-5df5-af8e-3ef8f813c49f',fields:Object.keys(METADATA_FIELD_TYPES),people:['IMProcessOwner','IMBackupOwner','IMDocumentationChampion','IMMetadataConfirmedBy','IMFilingActor'],types:['Text','Number','URL','Choice','User','DateTime','Note']};
export const METADATA_GROUPS=[
 {title:'Document identity',fields:['Title','IMFileName','IMFileIdentifier','IMFileItemID','IMFileLink','IMSourceLibrary','IMSourceIntakeFolder']},
 {title:'Classification and process',fields:['IMBusinessUnit','IMDepartment','IMDocumentType','IMProcessName','IMProcessTier','IMClassification']},
 {title:'Responsibilities',fields:['IMProcessOwner','IMBackupOwner','IMDocumentationChampion','IMMetadataConfirmedBy']},
 {title:'Review details',fields:['IMApprovalStatus','IMMetadataReviewStatus','IMMetadataConfirmedDate','IMReviewDueDate','IMCorrectionNotes']},
 {title:'Manual filing details',fields:['IMTargetLibrary','IMTargetFolderPath','IMFlowProcessingStatus','IMLastFlowRunTime','IMFlowErrorDetails']}
];
export interface MetadataFilters {search:string;team:string;category:string;status:string;classification:string;owner:string;approver:string;processing:string;queue:string;}
export const EMPTY_METADATA_FILTERS:MetadataFilters={search:'',team:'',category:'',status:'',classification:'',owner:'',approver:'',processing:'',queue:''};
export const METADATA_QUEUES=[{key:'',text:'All records'},{key:'pending',text:'Pending review'},{key:'incomplete',text:'Incomplete'},{key:'ready',text:'Ready for filing'},{key:'blocked',text:'Blocked / on hold'}];
export function queueMatches(record:MetadataRecord,queue:string):boolean {
 if(queue==='pending')return record.IMMetadataReviewStatus==='Pending Manual Metadata Review'||record.IMFilingState==='Awaiting Review';
 if(queue==='incomplete')return record.IMMetadataReviewStatus==='Metadata Incomplete';
 if(queue==='ready')return record.IMMetadataReviewStatus==='Ready for Filing'||record.IMFilingState==='Metadata Applied';
 if(queue==='blocked')return record.IMMetadataReviewStatus==='On Hold'||record.IMFlowProcessingStatus==='Blocked';
 return queue==='';
}
export function filterMetadata(records:MetadataRecord[],filters:MetadataFilters):MetadataRecord[]{
 const query=filters.search.trim().toLocaleLowerCase();
 return records.filter(r=>(!query||[r.Title,r.IMFileName,r.IMFileIdentifier,r.IMBusinessUnit,r.IMDepartment,r.IMProcessName,r.IMDocumentationChampion?.Title,r.IMProcessOwner?.Title,r.IMCorrectionNotes].some(v=>String(v||'').toLocaleLowerCase().indexOf(query)>=0))
 &&(!filters.team||r.IMBusinessUnit===filters.team)&&(!filters.category||r.IMDocumentType===filters.category)&&(!filters.status||r.IMMetadataReviewStatus===filters.status)
 &&(!filters.classification||r.IMClassification===filters.classification)&&(!filters.owner||String(r.IMDocumentationChampion?.Id)===filters.owner)
 &&(!filters.approver||String(r.IMProcessOwner?.Id)===filters.approver)&&(!filters.processing||r.IMFlowProcessingStatus===filters.processing)&&queueMatches(r,filters.queue));
}
export function sortMetadata(records:MetadataRecord[],key:string,descending:boolean):MetadataRecord[]{
 return records.slice().sort((a,b)=>{
  if(key==='IMReviewDueDate'){
   const left=a.IMReviewDueDate?sharePointDate(a.IMReviewDueDate).getTime():NaN,right=b.IMReviewDueDate?sharePointDate(b.IMReviewDueDate).getTime():NaN;
   if(isNaN(left)||isNaN(right))return isNaN(left)&&isNaN(right)?a.Id-b.Id:isNaN(left)?1:-1;
   return (left-right)*(descending?-1:1);
  }
  const value=(r:MetadataRecord):string=>key==='IMDocumentationChampion'?r.IMDocumentationChampion?.Title||'':String(r[key]||'');
  return (value(a).localeCompare(value(b),undefined,{numeric:true})||a.Id-b.Id)*(descending?-1:1);
 });
}
export function validFileItemId(value:unknown):boolean {return value===null||value===undefined||typeof value==='number'&&Number.isSafeInteger(value)&&value>0;}
