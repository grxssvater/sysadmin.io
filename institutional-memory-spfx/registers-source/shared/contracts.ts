export const PROCESS_LIST_ID = '4587ba98-4be5-510c-8f1a-0284141f9fe2';
export const FIELD_NAMES = ['Title','IMPilotTeam','IMDepartmentFunction','IMProcessTier','IMProcessOwner','IMBackupOwner','IMDocumentationChampion','IMLinkedSOP','IMStatus','IMNextReviewDate','IMBusinessUnit'];
export interface Person { Id: number; Title: string; EMail?: string; Key?: string; }
export interface LinkValue { Url: string; Description: string; }
export type FieldValue = string | number | boolean | Person | LinkValue | null;
export interface FieldSchema {
  InternalName: string; Title: string; TypeAsString: string; Required: boolean;
  DefaultValue?: string; Choices?: string[]; MaxLength?: number; ReadOnlyField?: boolean; Hidden?: boolean;
  RichText?: boolean; AppendOnly?: boolean; DisplayFormat?: number;
}
export interface PermissionMask { High: string | number; Low: string | number; }
export interface Permissions { read: boolean; add: boolean; edit: boolean; remove: boolean; versions: boolean; }
export interface Attachment { FileName: string; ServerRelativeUrl: string; }
export interface RegisterRecord {
  Id: number; Title: string;
  EffectiveBasePermissions?: PermissionMask; AttachmentFiles?: Attachment[];
  '@odata.etag'?: string; 'odata.etag'?: string; [key: string]: unknown;
}
export interface ProcessRecord extends RegisterRecord {
  IMPilotTeam?: string; IMProcessTier?: string;
  IMProcessOwner?: Person; IMStatus?: string; IMNextReviewDate?: string;
}
export interface KeyManRiskRecord extends RegisterRecord {
  IMCriticalRolePerson: string; IMPilotTeam?: string; IMRelatedProcess?: string;
  IMDependencyLevel?: string; IMRiskRating?: string; IMStatus?: string;
  IMBackupOwner?: Person; IMImpactIfUnavailable?: string; IMMitigationPlan?: string;
}
export interface RegisterConfiguration { listId: string; fields: string[]; people: string[]; types: string[]; }
export interface DecisionRecord extends RegisterRecord {
  IMPilotTeam?: string; IMDecisionCategory?: string; IMDecisionDate?: string;
  IMDecisionOwner?: Person; IMApprover?: Person; IMRationaleSummary?: string;
  IMLinkedDocument?: LinkValue; IMClassification?: string; IMStatus?: string;
}
export interface RegisterSchema {
  fields: FieldSchema[]; permissions: Permissions; attachments: boolean; versions: boolean; rootUrl: string;
}
export interface VersionRecord { VersionLabel: string; Created: string; CreatedBy?: Person; [key: string]: unknown; }
export interface SaveResult<T extends RegisterRecord=ProcessRecord> { record: T; attachmentFailures: { name: string; operation: 'add' | 'remove' }[]; }
export interface PeopleSuggestion { key: string; text: string; secondaryText?: string; }
export interface RegisterService<T extends RegisterRecord=ProcessRecord> {
  schema(): Promise<RegisterSchema>; records(): Promise<T[]>; record(id: number): Promise<T>;
  people(query: string): Promise<PeopleSuggestion[]>; resolvePerson(person: PeopleSuggestion): Promise<Person>;
  save(values: Record<string, FieldValue>, original: T | undefined, files: File[], removed: Attachment[]): Promise<SaveResult<T>>;
  versions(id: number): Promise<VersionRecord[]>; recycle(record: T): Promise<void>;
}
