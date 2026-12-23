import { SPHttpClient } from '@microsoft/sp-http';
import { Attachment, FieldValue, RegisterRecord, RegisterSchema, SaveResult } from './contracts';
import { TrackerDefinition, validateTracker } from './governanceTrackers';
import { SharePointRegisterService } from './sharePointRegisterService';
export class GovernanceTrackerService extends SharePointRegisterService<RegisterRecord>{
  private verifiedSchema:RegisterSchema|undefined;
  public constructor(client:SPHttpClient,webUrl:string,private readonly definition:TrackerDefinition){super(client,webUrl,definition.configuration);}
  public async schema():Promise<RegisterSchema>{const schema=await super.schema();
    if(schema.fields.some(f=>f.TypeAsString!==this.definition.types[f.InternalName]||f.TypeAsString==='DateTime'&&f.DisplayFormat!==1))throw new Error('The register field format changed. Use the original list and contact the site owner.');
    this.verifiedSchema=schema;return schema;}
  public async save(values:Record<string,FieldValue>,original:RegisterRecord|undefined,files:File[],removed:Attachment[]):Promise<SaveResult<RegisterRecord>>{
    const schema=this.verifiedSchema||await this.schema();if(Object.keys(validateTracker(schema.fields,values,this.definition)).length)throw new Error('Complete the highlighted fields.');
    return super.save(values,original,files,removed);
  }
}
