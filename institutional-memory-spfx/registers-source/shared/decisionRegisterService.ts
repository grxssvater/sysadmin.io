import { SPHttpClient } from '@microsoft/sp-http';
import { DecisionRecord, RegisterSchema } from './contracts';
import { DECISION_FIELD_TYPES, DECISION_REGISTER } from './decisionRegister';
import { SharePointRegisterService } from './sharePointRegisterService';

export class DecisionRegisterService extends SharePointRegisterService<DecisionRecord> {
  public constructor(client:SPHttpClient,webUrl:string){super(client,webUrl,DECISION_REGISTER);}
  public async schema():Promise<RegisterSchema>{
    const schema=await super.schema();
    if(schema.fields.some(f=>f.TypeAsString!==DECISION_FIELD_TYPES[f.InternalName]) || schema.fields.find(f=>f.InternalName==='IMDecisionDate')?.DisplayFormat!==1){
      throw new Error('The decision field format has changed. Use the original register and contact the site owner before editing.');
    }
    return schema;
  }
}
