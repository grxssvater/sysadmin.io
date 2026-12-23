import { SPHttpClient } from '@microsoft/sp-http';
import { FIELD_NAMES, PROCESS_LIST_ID, ProcessRecord } from './contracts';
import { SharePointRegisterService } from './sharePointRegisterService';

export class ProcessInventoryService extends SharePointRegisterService<ProcessRecord> {
  public constructor(client:SPHttpClient,webUrl:string) {
    super(client,webUrl,{listId:PROCESS_LIST_ID,fields:FIELD_NAMES,people:['IMProcessOwner','IMBackupOwner','IMDocumentationChampion'],types:['Text','Choice','User','URL','DateTime']});
  }
}
