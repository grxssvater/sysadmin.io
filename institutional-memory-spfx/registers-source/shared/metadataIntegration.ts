import { FieldValue, PermissionMask, Person } from './contracts';
import type { MetadataRecord } from './metadataFiling';
import { validatePath } from '../intake/intakeLogic';

export const REVIEW_LIST='f85a2cb1-6211-5df5-af8e-3ef8f813c49f';
export const RECEIPT_LIST='172c64b9-7f1e-562d-8ff5-934572346f05';
export const INTAKE_LIST='426589e9-8fdb-5362-98ef-5d28262f8ac2';
export const ROUTE_LIST='ac7b8df2-267a-57f6-b917-e917def9ac81';
export const SITE_PATH='/sites/CSH-InstitutionalMemory';
export const INTEGRATION_FIELD_TYPES:Record<string,string>={
 IMIntegrationKey:'Text',IMIntakeReceiptId:'Number',IMSourceFileUniqueId:'Text',IMUploadBatchId:'Text',
 IMSourcePath:'Note',IMCurrentFilePath:'Note',IMSourceByteCount:'Number',IMSourceVersion:'Text',
 IMProjectionState:'Choice',IMFilingState:'Choice',IMAppliedFileETag:'Text',IMAppliedReviewVersion:'Text',
 IMFilingOperationId:'Text',IMFilingTargetPath:'Note',IMFilingStartedAt:'DateTime',IMFilingCompletedAt:'DateTime',
 IMFilingActor:'User',IMIntegrationError:'Note',IMSubmissionReason:'Note',IMFilingSourceHistory:'Note'
};
export const INTEGRATED_READ_ONLY_FIELDS=[...Object.keys(INTEGRATION_FIELD_TYPES),'IMFileName','IMFileIdentifier','IMFileItemID','IMFileLink','IMSourceLibrary','IMSourceIntakeFolder','IMBusinessUnit','IMTargetLibrary','IMTargetFolderPath','IMMetadataConfirmedBy','IMMetadataConfirmedDate','IMMetadataReviewStatus','IMFlowProcessingStatus','IMLastFlowRunTime','IMFlowErrorDetails'];
export const FILING_CATEGORIES=['01 Core Processes and SOPs','02 Workflows and Process Maps','03 Initiative Records','04 Decision Records','05 Lessons Learned','06 Handover Records','07 Evidence and Supporting Documents'];
export const CATEGORY_BY_TYPE:Record<string,string>={
 'SOP / Process Document':FILING_CATEGORIES[0],'Workflow / Process Map':FILING_CATEGORIES[1],
 'Initiative Record':FILING_CATEGORIES[2],'Decision Record':FILING_CATEGORIES[3],
 'Lessons Learned':FILING_CATEGORIES[4],'Handover Record':FILING_CATEGORIES[5],
 'Evidence / Supporting Document':FILING_CATEGORIES[6]
};
export interface ReviewRoute {
 Id:number;Title:string;IMConfigRowId:number;IMIntakeLibraryId:string;IMReceiptListId:string;IMFolderRoot:string;
 IMReviewListId:string;IMReviewFolderPath:string;IMReviewFolderItemId:number;IMTargetLibraryId:string;IMTargetLibraryRoot:string;IMEnabled:boolean;
}
export interface LinkedReceipt {Id:number;IMReceiptKey:string;IMReceiptKind:string;IMSourceFileUniqueId:string;IMUploadBatchId:string;IMSubsidiaryKey:string;IMRelativePath:string;IMFileBytes:number;IMUploadOutcome:string;FileDirRef:string;}
export interface FileIdentity {UniqueId:string;Length:string;ServerRelativeUrl:string;ETag:string;UIVersionLabel:string;CheckOutType:number;TimeLastModified?:string;}
export interface FileItem {Id:number;FileRef:string;FileDirRef:string;ParentList:{Id:string};HasUniqueRoleAssignments:boolean;'odata.etag'?:string;'@odata.etag'?:string;[key:string]:unknown;}
export interface DocumentContext {route:ReviewRoute;receipt:LinkedReceipt;file:FileIdentity;item:FileItem;filePermissions:PermissionMask;record:MetadataRecord;targetCategories:{name:string;canAdd:boolean}[];canApply:boolean;canFile:boolean;metadataMatches:boolean;}
export interface IntegratedMetadataApi {
 inspectDocument(record:MetadataRecord):Promise<DocumentContext>;
 applyMetadata(record:MetadataRecord,context:DocumentContext):Promise<MetadataRecord>;
 fileDocument(record:MetadataRecord,context:DocumentContext,category:string,preserveFolders:boolean):Promise<MetadataRecord>;
 reconcileFiling(record:MetadataRecord):Promise<MetadataRecord>;
}
export const FILE_METADATA_MAP:Record<string,string>={
 IMBusinessUnit:'IMBusinessUnit',IMDepartment:'IMDepartmentFunction',IMDocumentType:'IMDocumentType',IMProcessName:'IMProcessName',
 IMProcessTier:'IMProcessTier',IMClassification:'IMClassification',IMProcessOwner:'IMPrimaryOwner',IMBackupOwner:'IMBackupOwner',
 IMDocumentationChampion:'IMDocumentationChampion',IMApprovalStatus:'IMApprovalStatus',IMReviewDueDate:'IMNextReviewDate',
 IMCorrectionNotes:'IMCorrectionNotes',IMSubmissionReason:'IMUploadReason'
};
const PEOPLE=new Set(['IMProcessOwner','IMBackupOwner','IMDocumentationChampion']);
export function canonicalGuid(value:unknown):string {
 if(typeof value!=='string'||!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value))throw new Error('The linked file identity is invalid. Refresh or contact the site owner.');
 return value.toLowerCase();
}
export function integrationKey(fileId:unknown):string {return 'intake:'+INTAKE_LIST+':'+canonicalGuid(fileId);}
export function validateReviewBoundary(record:MetadataRecord,route:ReviewRoute,receipt:LinkedReceipt):void {
 const id=canonicalGuid(record.IMSourceFileUniqueId);
 if(record.IMIntegrationKey!==integrationKey(id)||record.IMProjectionState!=='Ready'||!route.IMEnabled||route.IMIntakeLibraryId!==INTAKE_LIST||route.IMReceiptListId!==RECEIPT_LIST||route.IMReviewListId!==REVIEW_LIST
 ||route.IMFolderRoot!==SITE_PATH+'/Institutional Memory  Intake/'+route.Title||route.IMReviewFolderPath!==SITE_PATH+'/Lists/MetadataReviewQueue/'+route.Title
 ||record.FileDirRef!==route.IMReviewFolderPath||record.IMBusinessUnit!==route.Title||!Number.isInteger(route.IMReviewFolderItemId)||route.IMReviewFolderItemId<1
 ||receipt.Id!==record.IMIntakeReceiptId||receipt.IMReceiptKind!=='File'||receipt.IMUploadOutcome!=='Uploaded'||receipt.IMReceiptKey!=='file:'+id||canonicalGuid(receipt.IMSourceFileUniqueId)!==id
 ||receipt.IMSubsidiaryKey!==String(route.IMConfigRowId)||receipt.IMUploadBatchId!==record.IMUploadBatchId||receipt.FileDirRef!==SITE_PATH+'/Lists/InstitutionalMemoryIntakeReceipts/'+route.Title
 ||record.IMSourcePath!==route.IMFolderRoot+'/'+receipt.IMRelativePath||Number(record.IMSourceByteCount)!==Number(receipt.IMFileBytes))throw new Error('The review, receipt and subsidiary route do not match. No file action was made.');
 if(!route.IMTargetLibraryRoot.startsWith(SITE_PATH+'/')||route.IMTargetLibraryRoot.includes('/../')||route.IMTargetLibraryRoot.endsWith('/'))throw new Error('The filing library route is invalid.');
 canonicalGuid(route.IMTargetLibraryId);validatePath(receipt.IMRelativePath);
}
export function destinationPath(route:ReviewRoute,receipt:LinkedReceipt,category:string,preserveFolders:boolean):string {
 if(!FILING_CATEGORIES.includes(category))throw new Error('Choose an existing filing category.');
 validatePath(receipt.IMRelativePath);
 const relative=preserveFolders?receipt.IMRelativePath:receipt.IMRelativePath.split('/').pop()!;
 const path=route.IMTargetLibraryRoot+'/'+category+'/'+relative;
 if(path.length>400)throw new Error('The filing path exceeds 400 characters. Choose direct filing into the category, or shorten the source path before trying again.');
 return path;
}
export function reviewedMetadata(record:MetadataRecord):Record<string,FieldValue>{
 const result:Record<string,FieldValue>={};
 for(const [source,target]of Object.entries(FILE_METADATA_MAP)){
  const value=record[source]===undefined||record[source]===''?null:record[source];
  result[target+(PEOPLE.has(source)?'Id':'')]=PEOPLE.has(source)?value?(value as Person).Id:null:value as FieldValue;
 }
 return result;
}
export function metadataEqual(record:MetadataRecord,item:FileItem):boolean {
 return Object.entries(reviewedMetadata(record)).every(([name,value])=>{
  const actual=item[name]===undefined?null:item[name];
  if(name==='IMNextReviewDate')return (!actual&&!value)||!!actual&&!!value&&new Date(String(actual)).getTime()===new Date(String(value)).getTime();
  return actual===value;
 });
}
export function requireFilingMetadata(record:MetadataRecord):void {
 if(!record.IMDocumentType||!record.IMClassification||!record.IMProcessName||!record.IMProcessOwner||!record.IMDocumentationChampion)throw new Error('Complete document type, classification, process name, process owner and documentation champion before filing.');
 if(record.IMFilingState!=='Metadata Applied')throw new Error('Apply the reviewed metadata to the file before filing.');
}
