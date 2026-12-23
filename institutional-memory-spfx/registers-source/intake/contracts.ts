export const INTAKE_LIBRARY = '426589e9-8fdb-5362-98ef-5d28262f8ac2';
export const LEGACY_RECEIPT_LIST = 'a84c7a29-3041-5061-84c8-4fbc743a41fa';
export const RECEIPT_LIST_TITLE = 'Institutional Memory Intake Receipts';
export const ROUTE_LIST = 'Institutional Memory Intake Routes';
export const INTAKE_ROOT = '/sites/CSH-InstitutionalMemory/Institutional Memory  Intake';
export const LIMITS = { files:500, folders:1000, fileBytes:250*1024*1024, batchBytes:2*1024*1024*1024, chunkBytes:5*1024*1024, pathCharacters:400 };
export interface IntakeRoute { Id:number; Title:string; IMConfigRowId:number; IMIntakeLibraryId:string; IMReceiptListId:string; IMFolderRoot:string; IMFolderItemId:number; IMEnabled:boolean; IMTargetLibraryRoot?:string; }
export interface IntakeSelection { files:SelectedFile[]; folders:string[]; }
export interface SelectedFile { file:File; path:string; }
export type FileState = 'Ready'|'Uploading'|'Uploaded'|'Failed'|'Needs verification'|'Not uploaded';
export interface UploadRow extends SelectedFile { state:FileState; progress:number; error?:string; stored?:StoredFile; }
export interface StoredFile { UniqueId:string; Length:string; ServerRelativeUrl:string; ListItemAllFields:{Id:number}; }
export interface IntakeMetadata { reason:string; documentType:string; classification:string; processName:string; }
export interface IntakeSchema { documentTypes:string[]; classifications:string[]; }
export interface IntakeBatch { id:string; path:string; itemId:number; route:IntakeRoute; }
export interface IntakeReceipt { Id:number; Title:string; IMReceiptKind?:string; IMUploadBatchId?:string; IMFileUrl?:{Url:string;Description:string}; IMRelativePath?:string; IMUploadOutcome?:string; IMNotificationState?:string; IMUploadedAt?:string; IMReviewRecordId?:number; IMReviewState?:string; IMCurrentFilePath?:string; Created:string; }
export interface IntakeResult { batch:IntakeBatch; rows:UploadRow[]; finalised:boolean; error?:string; }
export interface IntakeApi {
  routes():Promise<IntakeRoute[]>;
  schema():Promise<IntakeSchema>;
  receipts(route:IntakeRoute):Promise<IntakeReceipt[]>;
  upload(route:IntakeRoute,selection:IntakeSelection,metadata:IntakeMetadata,onRows:(rows:UploadRow[])=>void,cancelled:()=>boolean):Promise<IntakeResult>;
}
export class IntakeError extends Error { public constructor(public status:number,message:string){super(message);Object.setPrototypeOf(this,IntakeError.prototype);this.name='IntakeError';} }
