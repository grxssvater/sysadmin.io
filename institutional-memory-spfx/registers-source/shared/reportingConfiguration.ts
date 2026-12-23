import { PermissionMask } from './contracts';

export const REPORTING_CONFIGURATION_LIST = '5cd8dc21-5b58-5357-ba56-1c2ef0d74a20';
export const REPORTING_MODES = ['Production', 'Test only', 'Disabled'];

export interface ReportingRoute {
  Id: number;
  Title: string;
  IMSubsidiary: string;
  IMBusinessHeadEmail: string;
  IMBusinessHeadName?: string;
  IMReportingMode?: string;
  IMLibraryId?: string;
  IMIntakeFolderPath?: string;
  Modified?: string;
  EffectiveBasePermissions?: PermissionMask;
  '@odata.etag'?: string;
  'odata.etag'?: string;
}

export interface ReportingRouteDraft { recipient: string; mode: string; }
export interface ReportingConfigurationSchema {
  fields: Record<string, { TypeAsString: string; Required: boolean; MaxLength?: number }>;
  canRead: boolean;
}

export function validateRouteDraft(route: ReportingRoute, draft: ReportingRouteDraft): string[] {
  const errors: string[] = [];
  const email = draft.recipient.trim();
  if (!/^[^\s@;,]+@[^\s@;,]+\.[^\s@;,]+$/.test(email)) errors.push('Enter one valid business head email address.');
  if (REPORTING_MODES.indexOf(draft.mode) < 0) errors.push('Choose a supported reporting mode.');
  if (draft.mode === 'Production' && (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(route.IMLibraryId || '') || !(route.IMIntakeFolderPath || '').trim())) {
    errors.push('The Production route needs a valid library ID and intake folder. Ask a site owner to correct the route before enabling it.');
  }
  return errors;
}
