import { SPHttpClient } from '@microsoft/sp-http';
import { Attachment, FieldValue, RegisterSchema, SaveResult } from './contracts';
import { METADATA_FIELD_TYPES, METADATA_REGISTER, MetadataRecord, validFileItemId } from './metadataFiling';
import { SharePointRegisterService } from './sharePointRegisterService';
import { ReviewDocumentService } from './reviewDocumentService';
import { DocumentContext, INTEGRATION_FIELD_TYPES, INTEGRATED_READ_ONLY_FIELDS } from './metadataIntegration';

export class MetadataFilingService extends SharePointRegisterService<MetadataRecord> {
 private documents:ReviewDocumentService;
 public constructor(client:SPHttpClient,webUrl:string){super(client,webUrl,METADATA_REGISTER);this.documents=new ReviewDocumentService(client,webUrl,this);}
 protected expand():string{return super.expand().replace('$select=*,','$select=*,FileDirRef,FileSystemObjectType,');}
 public async schema():Promise<RegisterSchema>{
  const schema=await super.schema();
  if(schema.fields.some(f=>f.TypeAsString!==METADATA_FIELD_TYPES[f.InternalName]||f.TypeAsString==='DateTime'&&f.DisplayFormat!==(['IMFilingStartedAt','IMFilingCompletedAt'].includes(f.InternalName)?1:0)))throw new Error('The metadata register field format has changed. Use the original register and contact the site owner.');
  return schema;
 }
 public async records():Promise<MetadataRecord[]>{
  const rows=await super.records();
  if(rows.some(row=>row.FileSystemObjectType!==0&&row.FileSystemObjectType!==1))throw new Error('The review item type could not be verified. Refresh before continuing.');
  return rows.filter(row=>row.FileSystemObjectType===0);
 }
 public async save(values:Record<string,FieldValue>,original:MetadataRecord|undefined,files:File[],removed:Attachment[]):Promise<SaveResult<MetadataRecord>>{
  if(!validFileItemId(values.IMFileItemID))throw new Error('File Item ID must be a positive whole number, or left blank.');
  if(!original&&Object.keys(INTEGRATION_FIELD_TYPES).some(name=>values[name]!==null&&values[name]!==undefined))throw new Error('Verified review links are created by the intake integration.');
  if(original?.IMIntegrationKey){
   if(original.IMProjectionState!=='Ready'||['Applying Metadata','Filing'].includes(String(original.IMFilingState)))throw new Error('The linked review is still processing. Reconcile or refresh before editing.');
   if(INTEGRATED_READ_ONLY_FIELDS.some(name=>JSON.stringify(values[name]===undefined?null:values[name])!==JSON.stringify(original[name]===undefined?null:original[name])))throw new Error('Linked file identity and workflow fields are maintained by verified actions, not manual edits.');
  }
  return super.save(values,original,files,removed);
 }
 public inspectDocument(record:MetadataRecord):Promise<DocumentContext>{return this.documents.inspectDocument(record);}
 public applyMetadata(record:MetadataRecord,context:DocumentContext):Promise<MetadataRecord>{return this.documents.applyMetadata(record,context);}
 public fileDocument(record:MetadataRecord,context:DocumentContext,category:string,preserveFolders:boolean):Promise<MetadataRecord>{return this.documents.fileDocument(record,context,category,preserveFolders);}
 public reconcileFiling(record:MetadataRecord):Promise<MetadataRecord>{return this.documents.reconcileFiling(record);}
}
