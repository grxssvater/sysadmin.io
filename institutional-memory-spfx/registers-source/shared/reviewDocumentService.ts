import { ISPHttpClientOptions, SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { FieldSchema, PermissionMask, RegisterService } from './contracts';
import { MetadataRecord } from './metadataFiling';
import { DocumentContext, FILING_CATEGORIES, FileIdentity, FileItem, INTAKE_LIST, LinkedReceipt, RECEIPT_LIST, REVIEW_LIST, ROUTE_LIST, ReviewRoute, canonicalGuid, destinationPath, metadataEqual, requireFilingMetadata, reviewedMetadata, validateReviewBoundary } from './metadataIntegration';
import { RegisterError, permissions } from './registerLogic';
import { guid, literal, parentPaths } from '../intake/intakeLogic';

const ACTIVE=['Applying Metadata','Filing'];
const etag=(record:MetadataRecord):string=>String(record['@odata.etag']||record['odata.etag']||'');
// The established ES5-targeted error subclass has Error's prototype at runtime.
const isRegisterError=(error:unknown):error is RegisterError=>error instanceof Error&&error.name==='RegisterError'&&typeof(error as RegisterError).status==='number';

/** File operations always use the same signed-in SPHttpClient as the register. */
export class ReviewDocumentService {
 private busy=false;
 public constructor(private client:SPHttpClient,private web:string,private reviews:RegisterService<MetadataRecord>){}
 private async request(url:string,options?:ISPHttpClientOptions):Promise<SPHttpClientResponse>{
  let response:SPHttpClientResponse;
  try{response=options?await this.client.post(url,SPHttpClient.configurations.v1,options):await this.client.get(url,SPHttpClient.configurations.v1,{headers:{Accept:'application/json;odata=nometadata','OData-Version':'3.0','Cache-Control':'no-cache'}});}
  catch{throw new RegisterError(0,'The connection was interrupted. The file operation may have completed. Reconcile the review before retrying.');}
  if(!response.ok)throw new RegisterError(response.status,response.status===412?'The review or file changed. Your entries are retained; refresh and review the current versions.':response.status===409?'The destination already exists. Nothing was overwritten. Reconcile before choosing another destination.':response.status===403?'Your current SharePoint permissions do not allow this file action.':response.status===404?'The linked file, receipt or folder is unavailable. Reconcile the review.':'SharePoint could not complete this operation. Inspect the review and file before retrying.');
  return response;
 }
 private options(body:unknown,match?:string):ISPHttpClientOptions{return {headers:{Accept:'application/json;odata=nometadata','Content-Type':'application/json;odata=nometadata','OData-Version':'3.0',...(match?{'IF-MATCH':match,'X-HTTP-Method':'MERGE'}:{})},body:JSON.stringify(body)};}
 private async json<T>(url:string):Promise<T>{return (await this.request(url)).json();}
 private list(id:string):string{return this.web+"/_api/web/lists(guid'"+canonicalGuid(id)+"')";}
 private file(id:string):string{return this.web+"/_api/web/GetFileById(guid'"+canonicalGuid(id)+"')";}
 private folder(path:string,suffix=''):string{return this.web+"/_api/web/GetFolderByServerRelativePath(decodedurl=@path)"+suffix+"?@path='"+literal(path)+"'";}
 private async mask(url:string):Promise<PermissionMask>{return this.json(url+'/EffectiveBasePermissions');}
 private async patchReview(record:MetadataRecord,values:Record<string,unknown>):Promise<MetadataRecord>{
  if(!etag(record))throw new Error('The review version is unavailable. Refresh before continuing.');
  await this.request(this.list(REVIEW_LIST)+'/items('+record.Id+')',this.options(values,etag(record)));
  return this.reviews.record(record.Id);
 }
 private async fileData(id:string):Promise<{file:FileIdentity;item:FileItem}>{
  const file=await this.json<FileIdentity>(this.file(id)+'?$select=UniqueId,Length,ServerRelativeUrl,ETag,UIVersionLabel,CheckOutType,TimeLastModified');
  const identity=await this.json<FileItem>(this.file(id)+'/ListItemAllFields?$select=Id,ParentList/Id&$expand=ParentList');
  const itemId=Number(identity.Id||identity.ID);if(!Number.isSafeInteger(itemId)||itemId<1)throw new Error('The file item identity could not be verified.');
  // File/ListItemAllFields serializes date fields in the site's regional time
  // without an offset. The canonical list item returns the stored UTC instant.
  const response=await this.request(this.list(identity.ParentList.Id)+'/items('+itemId+')?$select=*,Id,FileRef,FileDirRef,HasUniqueRoleAssignments,ParentList/Id&$expand=ParentList');
  const item:FileItem=await response.json();item['odata.etag']=item['odata.etag']||item['@odata.etag']||response.headers.get('ETag')||undefined;
  item.Id=Number(item.Id||item.ID);if(!Number.isSafeInteger(item.Id)||item.Id<1)throw new Error('The current file item identity could not be verified.');
  if(!file.ETag||!item['odata.etag']||canonicalGuid(file.UniqueId)!==canonicalGuid(id))throw new Error('The file version/identity could not be verified.');
  return {file,item};
 }
 private currentReferences(file:FileIdentity,item:FileItem):Record<string,unknown>{
  const href=new URL(this.web).origin+file.ServerRelativeUrl.split('/').map(encodeURIComponent).join('/');
  return {IMFileItemID:item.Id,IMFileLink:href.length<=255?{Url:href,Description:file.ServerRelativeUrl.split('/').pop()||'Current document'}:null};
 }
 private sameReview(expected:MetadataRecord,actual:MetadataRecord):void {if(!etag(expected)||etag(expected)!==etag(actual))throw new RegisterError(412,'This review changed. Refresh before applying file actions.');}
 private async routeAndReceipt(record:MetadataRecord):Promise<{route:ReviewRoute;receipt:LinkedReceipt}>{
  const id=Number(record.IMIntakeReceiptId);if(!Number.isSafeInteger(id)||id<1)throw new Error('This historical/manual row has no verified intake receipt. Its register data remains available.');
  const receipt=await this.json<LinkedReceipt>(this.list(RECEIPT_LIST)+'/items('+id+')?$select=Id,IMReceiptKey,IMReceiptKind,IMSourceFileUniqueId,IMUploadBatchId,IMSubsidiaryKey,IMRelativePath,IMFileBytes,IMUploadOutcome,FileDirRef');
  if(!/^\d+$/.test(receipt.IMSubsidiaryKey))throw new Error('Invalid receipt route identity.');
  const data=await this.json<{value:ReviewRoute[]}>(this.list(ROUTE_LIST)+'/items?$filter=IMConfigRowId eq '+Number(receipt.IMSubsidiaryKey)+'&$top=2');
  if(!Array.isArray(data.value)||data.value.length!==1)throw new Error('The subsidiary review route is ambiguous.');
  const route=data.value[0];validateReviewBoundary(record,route,receipt);
  const library=await this.json<{RootFolder:{ServerRelativeUrl:string}}>(this.list(route.IMTargetLibraryId)+'?$select=RootFolder/ServerRelativeUrl&$expand=RootFolder');
  if(library.RootFolder.ServerRelativeUrl!==route.IMTargetLibraryRoot)throw new Error('The target library identity changed.');
  return {route,receipt};
 }
 public async inspectDocument(record:MetadataRecord):Promise<DocumentContext>{
  const fresh=await this.reviews.record(record.Id);const {route,receipt}=await this.routeAndReceipt(fresh);
  const {file,item}=await this.fileData(String(fresh.IMSourceFileUniqueId));
  const inIntake=canonicalGuid(item.ParentList.Id)===INTAKE_LIST&&file.ServerRelativeUrl===fresh.IMSourcePath;
  const filed=canonicalGuid(item.ParentList.Id)===canonicalGuid(route.IMTargetLibraryId)&&file.ServerRelativeUrl===fresh.IMFilingTargetPath&&file.ServerRelativeUrl.startsWith(route.IMTargetLibraryRoot+'/');
  if(!inIntake&&!filed||Number(file.Length)!==Number(receipt.IMFileBytes))throw new Error('The file location or size changed outside this review. Reconciliation is required.');
  if(item.HasUniqueRoleAssignments)throw new Error('This file has custom permissions. A governance review is required before automated file actions.');
  const filePermissions=await this.mask(this.file(file.UniqueId)+'/ListItemAllFields');
  const targetCategories=await Promise.all(FILING_CATEGORIES.map(async name=>{
   try{const folder=await this.json<{ListItemAllFields?:{Id?:number;ParentList?:{Id?:string}};ServerRelativeUrl:string}>(this.folder(route.IMTargetLibraryRoot+'/'+name)+'&$select=ServerRelativeUrl,ListItemAllFields/Id,ListItemAllFields/ParentList/Id&$expand=ListItemAllFields,ListItemAllFields/ParentList');
    if(folder.ServerRelativeUrl!==route.IMTargetLibraryRoot+'/'+name)throw new Error('Filing category identity changed.');
    // Limited Access can reveal the folder resource while omitting its secured
    // list-item expansion. An unavailable identity never authorizes filing.
    const identity=folder.ListItemAllFields;
    if(!identity?.ParentList?.Id||!Number.isSafeInteger(identity.Id)||Number(identity.Id)<1)return {name,canAdd:false};
    if(canonicalGuid(identity.ParentList.Id)!==canonicalGuid(route.IMTargetLibraryId))throw new Error('Filing category identity changed.');
    const mask=await this.mask(this.list(route.IMTargetLibraryId)+'/items('+identity.Id+')');return {name,canAdd:(Number(mask.Low)&7)===7};
   }catch(error){if(isRegisterError(error)&&[403,404].includes(error.status))return {name,canAdd:false};throw error;}
  }));
  const canApply=(inIntake||filed)&&permissions(fresh.EffectiveBasePermissions).edit&&permissions(filePermissions).edit&&file.CheckOutType===2&&['Awaiting Review','Metadata Applied','Filed'].includes(String(fresh.IMFilingState));
  return {record:fresh,route,receipt,file,item,filePermissions,targetCategories,canApply,canFile:inIntake&&canApply&&permissions(filePermissions).remove&&targetCategories.some(c=>c.canAdd),metadataMatches:metadataEqual(fresh,item)};
 }
 private async validateFileValues(record:MetadataRecord,listId:string):Promise<void>{
  const data=await this.json<{value:FieldSchema[]}>(this.list(listId)+'/fields?$filter=Hidden eq false and ReadOnlyField eq false');
  const values=reviewedMetadata(record);
  for(const [name,value]of Object.entries(values)){
   const internal=name.endsWith('Id')?name.slice(0,-2):name,field=data.value.find(f=>f.InternalName===internal);
   if(!field)throw new Error('A source metadata field is missing. Contact the site owner.');
   if(field.Required&&(value===null||value===''))throw new Error(field.Title+' is required on the source file.');
   if(value!==null&&field.TypeAsString==='Choice'&&!field.Choices?.includes(String(value)))throw new Error('Choose a valid source-file value for '+field.Title+'.');
   if(typeof value==='string'&&field.MaxLength&&value.length>field.MaxLength)throw new Error('Shorten '+field.Title+' before applying it to the file.');
  }
 }
 private start():void {if(this.busy)throw new Error('A file operation is already in progress.');this.busy=true;}
 private async claim(record:MetadataRecord,state:string,target?:string,history?:string[]):Promise<MetadataRecord>{
  if(!permissions(record.EffectiveBasePermissions).edit||ACTIVE.includes(String(record.IMFilingState)))throw new Error('This review is read-only or another file operation needs reconciliation.');
  const actor=await this.json<{Id:number}>(this.web+'/_api/web/currentuser?$select=Id');
  if(!Number.isSafeInteger(actor.Id)||actor.Id<1)throw new Error('The signed-in actor could not be verified.');
  return this.patchReview(record,{IMFilingState:state,IMFilingOperationId:guid(),IMFilingStartedAt:new Date().toISOString(),IMFilingActorId:actor.Id,IMFilingTargetPath:target===undefined?record.IMFilingTargetPath||null:target,...(history?{IMFilingSourceHistory:JSON.stringify(history)}:{}),IMIntegrationError:null});
 }
 private async noteFailure(record:MetadataRecord|undefined,error:unknown):Promise<void>{
  if(!record)return;
  try{const current=await this.reviews.record(record.Id);if(current.IMFilingOperationId===record.IMFilingOperationId)await this.patchReview(current,{IMFilingState:'Needs Review',IMIntegrationError:error instanceof Error?error.message:'The file operation needs reconciliation.'});}catch{/* A persisted claim remains if even the failure receipt cannot be saved. */}
 }
 public async applyMetadata(record:MetadataRecord,context:DocumentContext):Promise<MetadataRecord>{
  this.start();let claimed:MetadataRecord|undefined;
  try{
   const fresh=await this.inspectDocument(record);this.sameReview(record,fresh.record);
   if(!fresh.canApply||fresh.file.ETag!==context.file.ETag||fresh.item['odata.etag']!==context.item['odata.etag'])throw new RegisterError(412,'The file or permissions changed. Refresh before applying reviewed metadata.');
   const filed=canonicalGuid(fresh.item.ParentList.Id)===canonicalGuid(fresh.route.IMTargetLibraryId);
   await this.validateFileValues(fresh.record,fresh.item.ParentList.Id);claimed=await this.claim(fresh.record,'Applying Metadata');
   const actor=await this.json<{Id:number}>(this.web+'/_api/web/currentuser?$select=Id');const now=new Date().toISOString();
   const values={...reviewedMetadata(fresh.record),IMMetadataConfirmedById:actor.Id,IMMetadataConfirmedDate:now,IMMetadataReviewStatus:filed?'Filed':'Metadata Confirmed',IMLinkedRegisterItem:{Url:this.web+'/SitePages/Metadata-Filing-Register.aspx?recordId='+record.Id,Description:'Metadata review '+record.Id}};
   await this.request(this.list(fresh.item.ParentList.Id)+'/items('+fresh.item.Id+')',this.options(values,fresh.item['odata.etag']));
   const actual=await this.fileData(fresh.file.UniqueId);
   if(!metadataEqual(fresh.record,actual.item)||actual.file.ServerRelativeUrl!==fresh.file.ServerRelativeUrl)throw new Error('File metadata readback did not match. Reconcile before retrying.');
   return await this.patchReview(claimed,{...this.currentReferences(actual.file,actual.item),IMFilingState:filed?'Filed':'Metadata Applied',IMAppliedFileETag:actual.file.ETag,IMAppliedReviewVersion:etag(fresh.record),IMMetadataConfirmedById:actor.Id,IMMetadataConfirmedDate:now,IMMetadataReviewStatus:filed?'Filed':'Metadata Confirmed',IMFlowProcessingStatus:filed?'Complete':'In Progress',IMCurrentFilePath:actual.file.ServerRelativeUrl,IMIntegrationError:null});
  }catch(error){await this.noteFailure(claimed,error);throw error;}finally{this.busy=false;}
 }
 private async ensureTargetFolders(context:DocumentContext,path:string):Promise<void>{
  const base=context.route.IMTargetLibraryRoot;
  for(const relative of parentPaths(path.slice(base.length+1))){
   const target=base+'/'+relative;
   try{await this.json(this.folder(target));}
   catch(error){if(!isRegisterError(error)||error.status!==404)throw error;
    await this.request(this.web+"/_api/web/Folders/AddUsingPath(decodedurl=@path)?@path='"+literal(target)+"'",this.options({}));
    const item=await this.json<{HasUniqueRoleAssignments:boolean}>(this.folder(target,'/ListItemAllFields')+'&$select=HasUniqueRoleAssignments');
    if(item.HasUniqueRoleAssignments)throw new Error('A new filing folder did not inherit target access. Stop and contact the site owner.');
   }
  }
 }
 private async versionLabels(id:string):Promise<string[]>{
  const labels:string[]=[];let next:string|undefined=this.file(id)+'/Versions?$select=VersionLabel';const visited=new Set<string>();
  while(next){const parsed=new URL(next,this.web),base=new URL(this.web);if(parsed.origin!==base.origin||!parsed.pathname.startsWith(base.pathname+'/_api/')||visited.has(parsed.href))throw new Error('Invalid file-history continuation link.');visited.add(parsed.href);
   const data:{value:{VersionLabel:string}[];'odata.nextLink'?:string;'@odata.nextLink'?:string}=await this.json(parsed.href);if(!Array.isArray(data.value))throw new Error('File history could not be read.');labels.push(...data.value.map(v=>v.VersionLabel));next=data['odata.nextLink']||data['@odata.nextLink'];}
  return labels;
 }
 public async fileDocument(record:MetadataRecord,context:DocumentContext,category:string,preserveFolders:boolean):Promise<MetadataRecord>{
  this.start();let claimed:MetadataRecord|undefined;
  try{
   const fresh=await this.inspectDocument(record);this.sameReview(record,fresh.record);requireFilingMetadata(fresh.record);
   if(!fresh.canFile||!fresh.metadataMatches||!fresh.targetCategories.some(c=>c.name===category&&c.canAdd)||fresh.file.ETag!==context.file.ETag||fresh.file.ETag!==fresh.record.IMAppliedFileETag)throw new Error('The reviewed file version, metadata or filing permissions changed. Refresh and apply metadata again before filing.');
   const target=destinationPath(fresh.route,fresh.receipt,category,preserveFolders);
   try{await this.json(this.web+"/_api/web/GetFileByServerRelativePath(decodedurl=@path)?@path='"+literal(target)+"'");throw new RegisterError(409,'The destination file already exists. It was not overwritten.');}catch(error){if(!isRegisterError(error)||error.status!==404)throw error;}
   const history=Array.from(new Set([...await this.versionLabels(fresh.file.UniqueId),fresh.file.UIVersionLabel]));
   claimed=await this.claim(fresh.record,'Filing',target,history);await this.ensureTargetFolders(fresh,target);
   // SharePoint's move command ignores If-Match (controlled live probe).
   // Recheck immediately before the command and reconcile every uncertain
   // outcome; metadata updates still use actual item ETags atomically.
   const beforeMove=await this.fileData(fresh.file.UniqueId);
   if(beforeMove.file.ETag!==fresh.file.ETag||beforeMove.file.ServerRelativeUrl!==fresh.file.ServerRelativeUrl||beforeMove.file.CheckOutType!==2||!metadataEqual(fresh.record,beforeMove.item))throw new RegisterError(412,'The file changed before filing. Reconcile and review its latest version.');
   await this.request(this.file(fresh.file.UniqueId)+'/MoveToUsingPath',this.options({newPath:{DecodedUrl:target},moveOperations:0}));
   const actual=await this.fileData(fresh.file.UniqueId);
   if(actual.file.ServerRelativeUrl!==target||canonicalGuid(actual.item.ParentList.Id)!==canonicalGuid(fresh.route.IMTargetLibraryId)||Number(actual.file.Length)!==Number(fresh.file.Length)||actual.item.HasUniqueRoleAssignments||!metadataEqual(fresh.record,actual.item))throw new Error('The move could not be fully verified. Reconcile source and destination before retrying.');
   const movedHistory=[...await this.versionLabels(fresh.file.UniqueId),actual.file.UIVersionLabel];if(history.some(label=>!movedHistory.includes(label)))throw new Error('The file moved, but its version history could not be fully verified. Do not repeat the move.');
   await this.request(this.list(fresh.route.IMTargetLibraryId)+'/items('+actual.item.Id+')',this.options({IMMetadataReviewStatus:'Filed',IMTargetLibrary:fresh.route.Title,IMTargetFolderPath:fresh.route.IMTargetLibraryRoot+'/'+category},actual.item['odata.etag']));
   const verified=await this.fileData(fresh.file.UniqueId);if(verified.item.IMMetadataReviewStatus!=='Filed')throw new Error('The file moved but filing metadata needs reconciliation.');
   return await this.patchReview(claimed,{...this.currentReferences(verified.file,verified.item),IMFilingState:'Filed',IMMetadataReviewStatus:'Filed',IMFlowProcessingStatus:'Complete',IMCurrentFilePath:target,IMFilingCompletedAt:new Date().toISOString(),IMTargetLibrary:fresh.route.Title,IMTargetFolderPath:fresh.route.IMTargetLibraryRoot+'/'+category,IMIntegrationError:null});
  }catch(error){await this.noteFailure(claimed,error);throw error;}finally{this.busy=false;}
 }
 public async reconcileFiling(record:MetadataRecord):Promise<MetadataRecord>{
  this.start();try{
   const fresh=await this.inspectDocument(record);this.sameReview(record,fresh.record);
   if(!permissions(fresh.record.EffectiveBasePermissions).edit)throw new RegisterError(403,'This review is read-only.');
   if(ACTIVE.includes(String(fresh.record.IMFilingState))&&Date.now()-Date.parse(String(fresh.record.IMFilingStartedAt))<120000)throw new Error('An operation may still be running. Wait two minutes before reconciling.');
   const filed=fresh.file.ServerRelativeUrl===fresh.record.IMFilingTargetPath&&canonicalGuid(fresh.item.ParentList.Id)===canonicalGuid(fresh.route.IMTargetLibraryId);
   if(filed){if(!fresh.metadataMatches||!permissions(fresh.filePermissions).edit)throw new Error('The file is in the target library, but its metadata or access needs a governance check. Do not repeat the move.');
    let expected:unknown;try{expected=JSON.parse(String(fresh.record.IMFilingSourceHistory));}catch{throw new Error('The source history journal is unavailable. A governance check is required.');}
    const actual=[...await this.versionLabels(fresh.file.UniqueId),fresh.file.UIVersionLabel];if(!Array.isArray(expected)||expected.some(label=>typeof label!=='string'||!actual.includes(label)))throw new Error('The source version history is not fully preserved. A governance check is required; do not repeat the move.');
    const category=FILING_CATEGORIES.find(name=>fresh.file.ServerRelativeUrl.startsWith(fresh.route.IMTargetLibraryRoot+'/'+name+'/'));if(!category)throw new Error('The saved filing category could not be verified.');
    if(fresh.item.IMMetadataReviewStatus!=='Filed')await this.request(this.list(fresh.route.IMTargetLibraryId)+'/items('+fresh.item.Id+')',this.options({IMMetadataReviewStatus:'Filed',IMTargetLibrary:fresh.route.Title,IMTargetFolderPath:fresh.route.IMTargetLibraryRoot+'/'+category},fresh.item['odata.etag']));
    return this.patchReview(fresh.record,{...this.currentReferences(fresh.file,fresh.item),IMFilingState:'Filed',IMMetadataReviewStatus:'Filed',IMFlowProcessingStatus:'Complete',IMCurrentFilePath:fresh.file.ServerRelativeUrl,IMFilingCompletedAt:new Date().toISOString(),IMIntegrationError:null});}
   return this.patchReview(fresh.record,{IMFilingState:fresh.metadataMatches?'Metadata Applied':'Awaiting Review',IMAppliedFileETag:fresh.metadataMatches?fresh.file.ETag:null,IMCurrentFilePath:fresh.file.ServerRelativeUrl,IMIntegrationError:null});
  }finally{this.busy=false;}
 }
}
