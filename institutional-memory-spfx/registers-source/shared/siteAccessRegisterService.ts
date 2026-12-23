import { SPHttpClient } from '@microsoft/sp-http';
import { RegisterSchema } from './contracts';
import { ACCESS_FIELD_TYPES, SITE_ACCESS_REGISTER, SiteAccessRecord } from './siteAccessRegister';
import { SharePointRegisterService } from './sharePointRegisterService';

export class SiteAccessRegisterService extends SharePointRegisterService<SiteAccessRecord> {
  public constructor(client:SPHttpClient,webUrl:string) { super(client,webUrl,SITE_ACCESS_REGISTER); }
  public async schema():Promise<RegisterSchema> {
    const schema=await super.schema();
    if(schema.fields.some(field=>field.TypeAsString!==ACCESS_FIELD_TYPES[field.InternalName])
      || schema.fields.find(field=>field.InternalName==='IMLastAuditDate')?.DisplayFormat!==1) {
      throw new Error('The access register field format changed. Use the original register and contact the site owner before editing.');
    }
    return schema;
  }
}
