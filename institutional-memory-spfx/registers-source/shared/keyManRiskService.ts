import { SPHttpClient } from '@microsoft/sp-http';
import { KeyManRiskRecord } from './contracts';
import { KEY_MAN_RISK } from './keyManRisk';
import { SharePointRegisterService } from './sharePointRegisterService';

export class KeyManRiskService extends SharePointRegisterService<KeyManRiskRecord> {
  public constructor(client:SPHttpClient,webUrl:string) {super(client,webUrl,KEY_MAN_RISK);}
}
