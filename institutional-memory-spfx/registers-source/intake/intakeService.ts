import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { IntakeApi, IntakeBatch, IntakeError, IntakeMetadata, IntakeReceipt, IntakeResult, IntakeRoute, IntakeSchema, IntakeSelection, INTAKE_LIBRARY, LIMITS, ROUTE_LIST, StoredFile, UploadRow } from './contracts';
import { batchFolderBudget, batchFolderName, guid, literal, parentPaths, validRoute, validateSelection, writable } from './intakeLogic';

export class IntakeService implements IntakeApi {
 private busy=false;
 public constructor(private client:SPHttpClient,private webUrl:string){}
 private async request(url:string,options?:ISPHttpClientOptions):Promise<SPHttpClientResponse>{
  let response:SPHttpClientResponse;
  try{response=options?await this.client.post(url,SPHttpClient.configurations.v1,options):await this.client.get(url,SPHttpClient.configurations.v1,{headers:{Accept:'application/json;odata=nometadata','OData-Version':'3.0','Cache-Control':'no-cache'}});}
  catch{throw new IntakeError(0,options?'The connection was interrupted. The file or batch may have saved. Inspect the intake before retrying.':'Cannot reach SharePoint. Check your connection and refresh.');}
  if(!response.ok){const message=response.status===403?'You no longer have permission for this destination. Further uploads have stopped.':response.status===401?'Your sign-in expired. Sign in again before continuing.':response.status===409?'This file or folder already exists. It was not overwritten.':response.status===412?'The batch changed. Refresh its state before finalising.':response.status===429||response.status===503?'SharePoint is busy. Inspect the batch before retrying.':'SharePoint could not complete the request. Inspect the batch before retrying.';throw new IntakeError(response.status,message);}
  return response;
 }
 private options(body:unknown,headers?:Record<string,string>):ISPHttpClientOptions{return {headers:{Accept:'application/json;odata=nometadata','Content-Type':'application/json;odata=nometadata','OData-Version':'3.0',...headers},body:JSON.stringify(body)};}
 private async json<T>(url:string):Promise<T>{return (await this.request(url)).json();}
 private async all<T>(url:string):Promise<T[]>{
  const rows:T[]=[];const visited=new Set<string>();let next:string|undefined=url;
  while(next){const parsed=new URL(next,this.webUrl),web=new URL(this.webUrl);if(parsed.origin!==web.origin||!parsed.pathname.startsWith(web.pathname+'/_api/')||visited.has(parsed.href))throw new Error('Invalid SharePoint continuation link.');visited.add(parsed.href);const data:{value:T[];'odata.nextLink'?:string;'@odata.nextLink'?:string}=await this.json(parsed.href);if(!Array.isArray(data.value))throw new Error('Unexpected SharePoint response.');rows.push(...data.value);next=data['odata.nextLink']||data['@odata.nextLink'];}
  return rows;
 }
 private resource(kind:'Folder'|'File',path:string,suffix=''):string {
  const query=suffix.indexOf('?'),tail=query<0?suffix:suffix.slice(0,query),select=query<0?'':suffix.slice(query+1);
  // Parameter aliases keep long decoded paths out of the HTTP path segment.
  return this.webUrl+'/_api/web/Get'+kind+"ByServerRelativePath(decodedurl=@path)"+tail+"?@path='"+literal(path)+"'"+(select?'&'+select:'');
 }
 private folder(path:string,suffix=''):string{return this.resource('Folder',path,suffix);}
 private file(path:string,suffix=''):string{return this.resource('File',path,suffix);}
 private item(id:number):string{return this.webUrl+"/_api/web/lists(guid'"+INTAKE_LIBRARY+"')/items("+id+")";}
 private async checkRoute(route:IntakeRoute):Promise<void>{
  if(!validRoute(route)||!route.IMEnabled)throw new Error('This intake route is unavailable. Refresh or contact the site owner.');
  const folder=await this.json<{ServerRelativeUrl:string;ListItemAllFields?:{Id:number}}>(this.folder(route.IMFolderRoot,'?$select=ServerRelativeUrl,ListItemAllFields/Id&$expand=ListItemAllFields'));
  if(folder.ServerRelativeUrl!==route.IMFolderRoot)throw new Error('The intake folder identity changed. Contact the site owner.');
  if(!folder.ListItemAllFields)throw new IntakeError(403,'You do not have upload permission for this intake.');
  if(folder.ListItemAllFields.Id!==route.IMFolderItemId)throw new Error('The intake folder identity changed. Contact the site owner.');
  const mask=await this.json<{High:string;Low:string}>(this.item(route.IMFolderItemId)+'/EffectiveBasePermissions');if(!writable(mask))throw new IntakeError(403,'You do not have upload permission for this intake.');
 }
 public async routes():Promise<IntakeRoute[]>{
  const rows=await this.all<IntakeRoute>(this.webUrl+"/_api/web/lists/getByTitle('"+literal(ROUTE_LIST)+"')/items?$select=Id,Title,IMConfigRowId,IMIntakeLibraryId,IMReceiptListId,IMFolderRoot,IMFolderItemId,IMEnabled,IMTargetLibraryRoot&$top=100");
  const ids=new Set<string>();for(const route of rows){if(!validRoute(route)||ids.has(route.IMFolderRoot))throw new Error('The route configuration is invalid. Contact the site owner.');ids.add(route.IMFolderRoot);}
  const permitted:IntakeRoute[]=[];
  for(const route of rows.filter(r=>r.IMEnabled)){try{await this.checkRoute(route);permitted.push(route);}catch(e){if(!(e instanceof IntakeError)||e.status!==403)throw e;}}
  return permitted.sort((a,b)=>a.Title.localeCompare(b.Title));
 }
 public async schema():Promise<IntakeSchema>{
  const fields=await this.all<{InternalName:string;TypeAsString:string;Required:boolean;Choices?:string[]}>(this.webUrl+"/_api/web/lists(guid'"+INTAKE_LIBRARY+"')/fields?$filter=Hidden eq false and ReadOnlyField eq false");
  const expected:Record<string,string>={IMUploadBatchId:'Text',IMUploadState:'Choice',IMUploadFileState:'Text',IMExpectedFileCount:'Number',IMExpectedBytes:'Number',IMUploadReason:'Note',IMDocumentType:'Choice',IMClassification:'Choice',IMProcessName:'Text'};
  for(const name of Object.keys(expected))if(!fields.some(f=>f.InternalName===name&&f.TypeAsString===expected[name]))throw new Error('The intake schema differs from the approved release. Contact the site owner.');
  if(fields.some(f=>f.Required&&f.InternalName!=='FileLeafRef'))throw new Error('An unexpected required intake field needs review before uploading.');
  return {documentTypes:fields.find(f=>f.InternalName==='IMDocumentType')!.Choices||[],classifications:fields.find(f=>f.InternalName==='IMClassification')!.Choices||[]};
 }
 public async receipts(route:IntakeRoute):Promise<IntakeReceipt[]>{
  if(!validRoute(route))throw new Error('Invalid intake route.');
  // SharePoint trims to the caller's receipt-folder permissions. Filtering is organisation, not authorisation.
  return this.all(this.webUrl+"/_api/web/lists(guid'"+route.IMReceiptListId+"')/items?$select=Id,Title,IMReceiptKind,IMUploadBatchId,IMFileUrl,IMRelativePath,IMUploadOutcome,IMNotificationState,IMUploadedAt,IMReviewRecordId,IMReviewState,IMCurrentFilePath,Created&$filter=IMSubsidiaryKey eq '"+literal(String(route.IMConfigRowId))+"'&$orderby=Id desc&$top=100");
 }
 private async update(id:number,values:Record<string,unknown>,etag?:string):Promise<void>{
  let match=etag;
  if(!match){const response=await this.request(this.item(id)+'?$select=Id');const data=await response.json();match=response.headers.get('ETag')||data['odata.etag']||data['@odata.etag'];}
  if(!match)throw new Error('SharePoint did not return a version for this change.');
  await this.request(this.item(id),this.options(values,{'X-HTTP-Method':'MERGE','IF-MATCH':match}));
 }
 private async createFolder(path:string):Promise<{Id:number;HasUniqueRoleAssignments:boolean}>{
  await this.request(this.webUrl+"/_api/web/Folders/AddUsingPath(decodedurl=@path)?@path='"+literal(path)+"'",this.options({}));
  const item=await this.json<{Id:number;HasUniqueRoleAssignments:boolean}>(this.folder(path,'/ListItemAllFields?$select=Id,HasUniqueRoleAssignments'));
  if(item.HasUniqueRoleAssignments)throw new Error('The new folder did not inherit its subsidiary permissions. Stop and contact the site owner.');
  return item;
 }
 private async inspectFile(path:string):Promise<StoredFile>{return this.json(this.file(path,'?$select=UniqueId,Length,ServerRelativeUrl,ListItemAllFields/Id&$expand=ListItemAllFields'));}
 private async sendBinary(url:string,blob:Blob):Promise<unknown>{const response=await this.request(url,{headers:{Accept:'application/json;odata=nometadata','Content-Type':'application/octet-stream','OData-Version':'3.0'},body:blob});return response.json();}
 private async uploadFile(batch:IntakeBatch,row:UploadRow,metadata:IntakeMetadata,onProgress:(progress:number)=>void,cancelled:()=>boolean):Promise<StoredFile>{
  const parts=row.path.split('/');const name=parts.pop()!;const parent=batch.path+(parts.length?'/'+parts.join('/'):'');const path=parent+'/'+name;
  await this.checkRoute(batch.route);
  if(cancelled())throw new IntakeError(-1,'Cancelled before upload.');
  // A generated empty Blob avoids browsers reopening a zero-byte disk File for the request.
  // Large files use the same empty body to create their chunk-upload placeholder.
  await this.sendBinary(this.folder(parent,'/Files/AddUsingPath(decodedurl=@name,overwrite=false)')+"&@name='"+literal(name)+"'",row.file.size===0||row.file.size>LIMITS.chunkBytes?new Blob([]):row.file);
  if(row.file.size>LIMITS.chunkBytes){
   const upload=guid();let offset=0;
   while(offset<row.file.size){
    if(cancelled())throw new IntakeError(-1,'Upload interrupted. Inspect this file before retrying.');
    const end=Math.min(row.file.size,offset+LIMITS.chunkBytes);const operation=offset===0?"StartUpload(uploadId=guid'"+upload+"')":end===row.file.size?"FinishUpload(uploadId=guid'"+upload+"',fileOffset="+offset+")":"ContinueUpload(uploadId=guid'"+upload+"',fileOffset="+offset+")";
    const result=await this.sendBinary(this.file(path,'/'+operation),row.file.slice(offset,end));
    if(end<row.file.size){const body=result as Record<string,unknown>;const returned=body.value===undefined?(body.StartUpload===undefined?body.ContinueUpload:body.StartUpload):body.value;if(Number(returned)!==end)throw new Error('The upload offset could not be verified. Inspect this file before retrying.');}
    offset=end;onProgress(offset/row.file.size);
   }
  }
  const stored=await this.inspectFile(path);if(Number(stored.Length)!==row.file.size||stored.ServerRelativeUrl!==path||!stored.UniqueId)throw new Error('The saved file could not be verified. Inspect it before retrying.');
  await this.update(stored.ListItemAllFields.Id,{IMUploadBatchId:batch.id,IMUploadFileState:'Verified',IMDocumentType:metadata.documentType||null,IMClassification:metadata.classification||null,IMProcessName:metadata.processName||null,IMUploadReason:metadata.reason||null,IMSourceIntakeFolder:batch.route.IMFolderRoot});
  onProgress(1);return stored;
 }
 public async upload(route:IntakeRoute,selection:IntakeSelection,metadata:IntakeMetadata,onRows:(rows:UploadRow[])=>void,cancelled:()=>boolean):Promise<IntakeResult>{
  if(this.busy)throw new Error('An upload is already running.');this.busy=true;
  const batch:IntakeBatch={id:guid(),path:'',itemId:0,route};
  const rows:UploadRow[]=selection.files.map(row=>({...row,state:'Ready',progress:0}));
  let stopped=false;
  const notify=():void=>onRows(rows.map(row=>({...row})));
  try{
   validateSelection(selection,route.IMFolderRoot);await this.checkRoute(route);const schema=await this.schema();
   if(metadata.documentType&&!schema.documentTypes.includes(metadata.documentType)||metadata.classification&&!schema.classifications.includes(metadata.classification))throw new Error('Choose a current document type and classification.');
   if(metadata.reason.length>10000||metadata.processName.length>255)throw new Error('Shorten the submission reason or process name before uploading.');
   if(cancelled())throw new Error('Upload cancelled before any files were saved.');
   const user=await this.json<{Id:number;Title:string}>(this.webUrl+'/_api/web/currentuser?$select=Id,Title');
   batch.path=route.IMFolderRoot+'/'+batchFolderName(new Date(),user.Title,user.Id,batchFolderBudget(selection,route.IMFolderRoot));
   validateSelection(selection,batch.path);
   batch.itemId=(await this.createFolder(batch.path)).Id;
   await this.update(batch.itemId,{IMUploadBatchId:batch.id,IMUploadState:'Open',IMUploadReason:metadata.reason,IMExpectedFileCount:0,IMExpectedBytes:0});
   const folders=Array.from(new Set(selection.folders.concat(selection.files.reduce((all:string[],row)=>all.concat(parentPaths(row.path)),[])))).sort((a,b)=>a.split('/').length-b.split('/').length||a.localeCompare(b));
   for(const path of folders){if(cancelled())break;await this.createFolder(batch.path+'/'+path);}
   for(const row of rows){
    if(cancelled()||stopped){row.state='Not uploaded';notify();continue;}
    row.state='Uploading';notify();
    try{row.stored=await this.uploadFile(batch,row,metadata,progress=>{row.progress=progress;notify();},cancelled);row.state='Uploaded';}
    catch(e){row.error=e instanceof Error?e.message:'The file could not be uploaded.';row.state=e instanceof IntakeError&&e.status===409?'Failed':'Needs verification';if(e instanceof IntakeError&&(e.status===403||e.status===401||e.status===0||e.status===-1))stopped=true;}
    notify();
   }
   const complete=rows.filter(row=>row.state==='Uploaded');const state=cancelled()?'Cancelled':complete.length===rows.length?'Ready':'Partial';
   // Finalisation is a separate, version-protected write. Failure never replays uploaded files.
   await this.update(batch.itemId,{IMUploadState:state,IMExpectedFileCount:complete.length,IMExpectedBytes:complete.reduce((sum,row)=>sum+row.file.size,0)});
   return {batch,rows,finalised:true};
  }catch(e){return {batch,rows,finalised:false,error:e instanceof Error?e.message:'The batch needs verification. Inspect the intake before retrying.'};}
  finally{this.busy=false;for(const row of rows)if(row.state==='Ready')row.state='Not uploaded';notify();}
 }
}
