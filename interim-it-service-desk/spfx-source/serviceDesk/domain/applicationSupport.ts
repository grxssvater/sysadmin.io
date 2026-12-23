export interface ApplicationSupportRecord {
  AppRequestType?: string;
  AppPlatform?: string;
  AppVersion?: string;
  AppFeature?: string;
  AppError?: string;
  AppWhenStarted?: string;
  AppTerminalId?: string;
  AppMerchantReference?: string;
  AppAction?: string;
  AppReportType?: string;
  AppReportStart?: string;
  AppReportEnd?: string;
  AppReportFilters?: string;
  AppReportFormat?: string;
  AppBusinessPurpose?: string;
}

export interface ApplicationSupportDetails {
  appRequestType?: string;
  appPlatform?: string;
  appVersion?: string;
  appFeature?: string;
  appError?: string;
  appWhenStarted?: string;
  appTerminalId?: string;
  appMerchantReference?: string;
  appAction?: string;
  appReportType?: string;
  appReportStart?: string;
  appReportEnd?: string;
  appReportFilters?: string;
  appReportFormat?: string;
  appBusinessPurpose?: string;
}

export const applicationRequestTypes = [
  { key: 'PERSONAL', text: 'ExampleOrg Personal Banking' },
  { key: 'BUSINESS', text: 'ExampleOrg Business Banking - Phlox' },
  { key: 'CORPORATE', text: 'ExampleOrg Corporate Banking' },
  { key: 'POS_MANAGEMENT', text: 'POS Terminal Management' },
  { key: 'POS_SOFTWARE', text: 'POS Terminal Software' },
  { key: 'REPORT', text: 'Transaction Report Request' }
];

export interface ApplicationSubcategory {
  key: string;
  label: string;
  requestType: 'PERSONAL' | 'BUSINESS' | 'CORPORATE';
  targetHours: 4 | 24 | 48;
  suggestedPriority: 'P1' | 'P3' | 'P4';
  categoryGroup?: string;
  comment?: string;
  requiresApproval?: boolean;
  approvalRole?: string;
  isEngineeringDependent?: boolean;
  isNibssDependent?: boolean;
  isTelcoDependent?: boolean;
}

export const personalBankingSubcategories: ApplicationSubcategory[] = [
  {
    key: 'PERSONAL_ACCOUNT_GEN',
    label: 'Account number generation',
    requestType: 'PERSONAL',
    targetHours: 4,
    suggestedPriority: 'P1',
    comment: 'Requires proper review'
  },
  {
    key: 'PERSONAL_ATM_CARD',
    label: 'ATM card issues',
    requestType: 'PERSONAL',
    targetHours: 24,
    suggestedPriority: 'P3'
  },
  {
    key: 'PERSONAL_LOGIN_FAILURE',
    label: 'Unable to login',
    requestType: 'PERSONAL',
    targetHours: 24,
    suggestedPriority: 'P3',
    comment: 'Authentication / credential issues'
  },
  {
    key: 'PERSONAL_TRANSACTIONAL_ISSUES',
    label: 'Transactional issues',
    requestType: 'PERSONAL',
    targetHours: 24,
    suggestedPriority: 'P3'
  },
  {
    key: 'PERSONAL_FAILED_OTP',
    label: 'Failed OTP delivery',
    requestType: 'PERSONAL',
    targetHours: 48,
    suggestedPriority: 'P4',
    isTelcoDependent: true,
    comment: 'SMS / Telco gateway dependent'
  },
  {
    key: 'PERSONAL_USSD_FAILURE',
    label: 'USSD failure',
    requestType: 'PERSONAL',
    targetHours: 48,
    suggestedPriority: 'P4',
    isTelcoDependent: true,
    comment: 'Telco channel / Aggregator dependent'
  },
  {
    key: 'PERSONAL_SAVINGS',
    label: 'Savings issues (inability to liquidate, create plans, or auto-debit)',
    requestType: 'PERSONAL',
    targetHours: 48,
    suggestedPriority: 'P4',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'PERSONAL_APP_TECH',
    label: 'App technical issues (error messages and app glitches)',
    requestType: 'PERSONAL',
    targetHours: 24,
    suggestedPriority: 'P3',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'PERSONAL_SYSTEM_DOWNTIME',
    label: 'System downtime (Dashboard, Customer App, transactions, USSD)',
    requestType: 'PERSONAL',
    targetHours: 4,
    suggestedPriority: 'P1',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'PERSONAL_TRANSACTION_LIMIT',
    label: 'Transaction limit issues',
    requestType: 'PERSONAL',
    targetHours: 4,
    suggestedPriority: 'P1',
    comment: 'Requires proper review'
  },
  {
    key: 'PERSONAL_FACE_VERIFICATION',
    label: 'Face verification issues that cannot be resolved',
    requestType: 'PERSONAL',
    targetHours: 24,
    suggestedPriority: 'P3'
  },
  {
    key: 'PERSONAL_NOTIFICATIONS',
    label: 'Customers not receiving notifications despite notifications being enabled',
    requestType: 'PERSONAL',
    targetHours: 4,
    suggestedPriority: 'P1',
    comment: 'Requires proper review'
  },
  {
    key: 'PERSONAL_DELETE_ONBOARDING',
    label: 'Deletion of incomplete onboarding',
    requestType: 'PERSONAL',
    targetHours: 4,
    suggestedPriority: 'P1',
    requiresApproval: true,
    approvalRole: 'Operational Head',
    comment: 'Subject to email approval from Operational Head and proper review'
  },
  {
    key: 'PERSONAL_TIER_LEVEL',
    label: 'Tier level discrepancies',
    requestType: 'PERSONAL',
    targetHours: 24,
    suggestedPriority: 'P3'
  }
];

export const businessBankingSubcategories: ApplicationSubcategory[] = [
  {
    key: 'BUSINESS_UPDATE_EMAIL',
    label: 'Backend update of email addresses',
    requestType: 'BUSINESS',
    targetHours: 4,
    suggestedPriority: 'P1',
    requiresApproval: true,
    approvalRole: 'Supervisor',
    comment: 'Subject to email approval from Supervisor'
  },
  {
    key: 'BUSINESS_LOGIN_FAILURE',
    label: 'Unable to login',
    requestType: 'BUSINESS',
    targetHours: 24,
    suggestedPriority: 'P3',
    comment: 'Authentication / credential issues'
  },
  {
    key: 'BUSINESS_TRANSACTIONAL_ISSUES',
    label: 'Transactional issues',
    requestType: 'BUSINESS',
    targetHours: 24,
    suggestedPriority: 'P3'
  },
  {
    key: 'BUSINESS_FAILED_OTP',
    label: 'Failed OTP delivery',
    requestType: 'BUSINESS',
    targetHours: 48,
    suggestedPriority: 'P4',
    isTelcoDependent: true,
    comment: 'SMS / Telco gateway dependent'
  },
  {
    key: 'BUSINESS_USSD_FAILURE',
    label: 'USSD failure',
    requestType: 'BUSINESS',
    targetHours: 48,
    suggestedPriority: 'P4',
    isTelcoDependent: true,
    comment: 'Telco channel / Aggregator dependent'
  },
  {
    key: 'BUSINESS_KYC',
    label: 'KYC-related requests',
    requestType: 'BUSINESS',
    targetHours: 24,
    suggestedPriority: 'P3',
    requiresApproval: true,
    approvalRole: 'Supervisor',
    comment: 'Subject to approval'
  },
  {
    key: 'BUSINESS_BLOCKED_TERMINAL',
    label: 'Blocked terminal requests / Terminal unlock',
    requestType: 'BUSINESS',
    targetHours: 24,
    suggestedPriority: 'P3',
    comment: 'System automatically unblocks after 24 hours'
  },
  {
    key: 'BUSINESS_BRM_REFERRAL',
    label: 'Update of BRM referral codes',
    requestType: 'BUSINESS',
    targetHours: 4,
    suggestedPriority: 'P1',
    requiresApproval: true,
    approvalRole: 'Supervisor',
    comment: 'Subject to email approval from Supervisor'
  },
  {
    key: 'BUSINESS_SAVINGS',
    label: 'Savings-related issues: inability to liquidate savings plans',
    requestType: 'BUSINESS',
    targetHours: 48,
    suggestedPriority: 'P4',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'BUSINESS_ACCOUNT_GEN',
    label: 'Account number generation',
    requestType: 'BUSINESS',
    targetHours: 48,
    suggestedPriority: 'P4',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'BUSINESS_ACCOUNT_SYNC',
    label: 'Account synchronisation issues: accounts not found on Phlox but reflecting on Athena',
    requestType: 'BUSINESS',
    targetHours: 48,
    suggestedPriority: 'P4',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'BUSINESS_NAME_VALIDATION',
    label: 'Account name validation: account names failing to validate with other banks',
    requestType: 'BUSINESS',
    targetHours: 48,
    suggestedPriority: 'P4',
    isNibssDependent: true,
    comment: 'NIBSS timeline dependent'
  },
  {
    key: 'BUSINESS_EPIN_RECHARGE',
    label: 'E-Pin recharge issues: agents unable to recharge E-Pins',
    requestType: 'BUSINESS',
    targetHours: 4,
    suggestedPriority: 'P1'
  },
  {
    key: 'BUSINESS_TRANSACTION_LIMIT',
    label: 'Transaction limit issues: transfer and withdrawal',
    requestType: 'BUSINESS',
    targetHours: 4,
    suggestedPriority: 'P1',
    comment: 'Requires proper review'
  },
  {
    key: 'BUSINESS_APP_TECH',
    label: 'Application technical issues: app glitches and error messages',
    requestType: 'BUSINESS',
    targetHours: 24,
    suggestedPriority: 'P3',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  }
];

export const corporateBankingSubcategories: ApplicationSubcategory[] = [
  {
    key: 'CORP_LOGIN_FAILURE',
    label: 'Unable to login',
    requestType: 'CORPORATE',
    targetHours: 24,
    suggestedPriority: 'P3',
    comment: 'Authentication / credential issues'
  },
  {
    key: 'CORP_TRANSACTIONS',
    label: 'Transactional issues',
    requestType: 'CORPORATE',
    targetHours: 24,
    suggestedPriority: 'P3'
  },
  {
    key: 'CORP_FAILED_OTP',
    label: 'Failed OTP delivery',
    requestType: 'CORPORATE',
    targetHours: 48,
    suggestedPriority: 'P4',
    isTelcoDependent: true,
    comment: 'SMS / Telco gateway dependent'
  },
  {
    key: 'CORP_USSD_FAILURE',
    label: 'USSD failure',
    requestType: 'CORPORATE',
    targetHours: 48,
    suggestedPriority: 'P4',
    isTelcoDependent: true,
    comment: 'Telco channel / Aggregator dependent'
  },
  {
    key: 'CORP_APP_GLITCHES',
    label: 'Application glitches',
    requestType: 'CORPORATE',
    targetHours: 24,
    suggestedPriority: 'P3',
    isEngineeringDependent: true,
    comment: 'Engineering dependent'
  },
  {
    key: 'CORP_MERCHANT_SERVICES',
    label: 'Unable to enable Merchant Services',
    requestType: 'CORPORATE',
    targetHours: 4,
    suggestedPriority: 'P1',
    isEngineeringDependent: true,
    comment: 'Requires proper review with Dev team'
  }
];

// CX categories share the existing text field and retain segment-specific routing.
const cxCategories: Array<[string, string, string, 4 | 24 | 48, 'P1' | 'P3' | 'P4', string?]> = [
  ['PROFILE_UPDATE', 'Profile Update', 'Account Issue', 24, 'P3'],
  ['SMS_ALERT', 'Unable to receive SMS for alert', 'Account Issue', 48, 'P4', 'telco'],
  ['SOA_DISCREPANCY', 'Statement of account discrepancy', 'SOA Issue / Product Issue', 24, 'P3'],
  ['SOA_DOWNLOAD', 'Statement of account not downloading for agent and CX', 'SOA Issue / Product Issue', 24, 'P3', 'engineering'],
  ['KYC_LIMIT', 'KYC limit exceeded error', 'Transaction Issue', 24, 'P3'],
  ['DOUBLE_DEBIT', 'Double debit on single withdrawal transaction', 'Transaction Issue', 4, 'P1'],
  ['EPIN_LOADING', 'E-PIN error message while loading', 'Bills Payment', 4, 'P1'],
  ['CAC_PENDING', 'CAC pending issue', 'Products', 24, 'P3']
];
for (const [key, label, categoryGroup, targetHours, suggestedPriority, dependency] of cxCategories) {
  for (const requestType of (key === 'PROFILE_UPDATE' || key === 'SMS_ALERT' || key.indexOf('SOA_') === 0
    ? ['PERSONAL', 'BUSINESS'] : ['BUSINESS']) as Array<'PERSONAL' | 'BUSINESS'>) {
    const pool = requestType === 'PERSONAL' ? personalBankingSubcategories : businessBankingSubcategories;
    pool.push({ key: `${requestType}_${key}`, label, categoryGroup, requestType, targetHours,
      suggestedPriority, isTelcoDependent: dependency === 'telco', isEngineeringDependent: dependency === 'engineering' });
  }
}
for (const suffix of ['DELETE_ONBOARDING', 'TIER_LEVEL', 'FACE_VERIFICATION', 'NOTIFICATIONS', 'SYSTEM_DOWNTIME']) {
  const source = personalBankingSubcategories.find(item => item.key === `PERSONAL_${suffix}`);
  if (source) businessBankingSubcategories.push({ ...source, key: `BUSINESS_${suffix}`, requestType: 'BUSINESS' });
}
const merchantServices = corporateBankingSubcategories.find(item => item.key === 'CORP_MERCHANT_SERVICES');
if (merchantServices) personalBankingSubcategories.push({ ...merchantServices, key: 'PERSONAL_MERCHANT_SERVICES', requestType: 'PERSONAL' });
for (const item of [...personalBankingSubcategories, ...businessBankingSubcategories]) {
  if (!item.categoryGroup) item.categoryGroup = /TRANSACTION|LIMIT|DEBIT/.test(item.key) ? 'Transaction Issue'
    : /SAVINGS|APP_TECH|SYSTEM_DOWNTIME|MERCHANT|EPIN/.test(item.key) ? 'Products' : 'Account Issue';
}

export const allApplicationSubcategories: ApplicationSubcategory[] = [
  ...personalBankingSubcategories,
  ...businessBankingSubcategories,
  ...corporateBankingSubcategories
];

export function getSubcategoriesForRequestType(type?: string): ApplicationSubcategory[] {
  if (type === 'PERSONAL') return personalBankingSubcategories;
  if (type === 'BUSINESS') return businessBankingSubcategories;
  if (type === 'CORPORATE') return corporateBankingSubcategories;
  return [];
}

export function findSubcategory(type?: string, featureOrKey?: string): ApplicationSubcategory | undefined {
  if (!featureOrKey) return undefined;
  const target = featureOrKey.trim().toLowerCase();
  const pool = type ? getSubcategoriesForRequestType(type) : allApplicationSubcategories;
  return pool.find(item => item.key.toLowerCase() === target || item.label.toLowerCase() === target || target.startsWith(item.label.toLowerCase()));
}

export function getApplicationApprovalRole(type?: string, featureOrKey?: string): string | undefined {
  const sub = findSubcategory(type, featureOrKey);
  return sub?.requiresApproval ? (sub.approvalRole || 'Supervisor') : undefined;
}

export interface ApplicationField {
  key: keyof ApplicationSupportDetails;
  column: keyof ApplicationSupportRecord;
  label: string;
  types: string[];
  required: boolean;
  max: number;
  kind: 'choice' | 'text' | 'note' | 'date';
  choices: string[];
}

export const applicationFields: ApplicationField[] = [
  {
    key: 'appRequestType',
    column: 'AppRequestType',
    label: 'Request type',
    types: ['PERSONAL', 'BUSINESS', 'CORPORATE', 'POS_MANAGEMENT', 'POS_SOFTWARE', 'REPORT'],
    required: true,
    max: 80,
    kind: 'choice',
    choices: ['PERSONAL', 'BUSINESS', 'CORPORATE', 'POS_MANAGEMENT', 'POS_SOFTWARE', 'REPORT']
  },
  {
    key: 'appPlatform',
    column: 'AppPlatform',
    label: 'Mobile platform',
    types: ['PERSONAL'],
    required: false,
    max: 20,
    kind: 'choice',
    choices: ['Android', 'iOS']
  },
  {
    key: 'appVersion',
    column: 'AppVersion',
    label: 'App / software version',
    types: ['PERSONAL', 'POS_SOFTWARE'],
    required: false,
    max: 80,
    kind: 'text',
    choices: []
  },
  {
    key: 'appFeature',
    column: 'AppFeature',
    label: 'Affected feature / function',
    types: ['PERSONAL', 'BUSINESS', 'CORPORATE', 'POS_SOFTWARE'],
    required: true,
    max: 160,
    kind: 'text',
    choices: []
  },
  {
    key: 'appError',
    column: 'AppError',
    label: 'Error message / code',
    types: ['PERSONAL', 'BUSINESS', 'CORPORATE', 'POS_SOFTWARE'],
    required: false,
    max: 255,
    kind: 'text',
    choices: []
  },
  {
    key: 'appWhenStarted',
    column: 'AppWhenStarted',
    label: 'When did this start?',
    types: ['PERSONAL', 'BUSINESS', 'CORPORATE'],
    required: true,
    max: 100,
    kind: 'text',
    choices: []
  },
  {
    key: 'appTerminalId',
    column: 'AppTerminalId',
    label: 'Terminal ID',
    types: ['POS_MANAGEMENT', 'POS_SOFTWARE'],
    required: true,
    max: 80,
    kind: 'text',
    choices: []
  },
  {
    key: 'appMerchantReference',
    column: 'AppMerchantReference',
    label: 'Merchant reference',
    types: ['POS_MANAGEMENT'],
    required: true,
    max: 120,
    kind: 'text',
    choices: []
  },
  {
    key: 'appAction',
    column: 'AppAction',
    label: 'Action required',
    types: ['POS_MANAGEMENT'],
    required: true,
    max: 80,
    kind: 'choice',
    choices: ['Onboarding', 'Configuration', 'Reassignment', 'Deactivation', 'Other']
  },
  {
    key: 'appReportType',
    column: 'AppReportType',
    label: 'Report type',
    types: ['REPORT'],
    required: true,
    max: 120,
    kind: 'text',
    choices: []
  },
  {
    key: 'appReportStart',
    column: 'AppReportStart',
    label: 'Transaction start date',
    types: ['REPORT'],
    required: true,
    max: 10,
    kind: 'date',
    choices: []
  },
  {
    key: 'appReportEnd',
    column: 'AppReportEnd',
    label: 'Transaction end date',
    types: ['REPORT'],
    required: true,
    max: 10,
    kind: 'date',
    choices: []
  },
  {
    key: 'appReportFilters',
    column: 'AppReportFilters',
    label: 'Required filters',
    types: ['REPORT'],
    required: false,
    max: 1000,
    kind: 'note',
    choices: []
  },
  {
    key: 'appReportFormat',
    column: 'AppReportFormat',
    label: 'Output format',
    types: ['REPORT'],
    required: true,
    max: 20,
    kind: 'choice',
    choices: ['CSV', 'XLSX', 'PDF']
  },
  {
    key: 'appBusinessPurpose',
    column: 'AppBusinessPurpose',
    label: 'Business purpose',
    types: ['REPORT'],
    required: true,
    max: 1000,
    kind: 'note',
    choices: []
  }
];

export function applicationFieldsFor(type?: string): ApplicationField[] {
  return applicationFields.filter(field => field.key === 'appRequestType' || field.types.indexOf(type || '') >= 0);
}

export function clearApplicationDetails(): ApplicationSupportDetails {
  const cleared: ApplicationSupportDetails = {};
  applicationFields.forEach(field => { cleared[field.key] = ''; });
  return cleared;
}

export function validateApplicationDetails(draft: ApplicationSupportDetails): Record<string, string> {
  const errors: Record<string, string> = {};
  for (const field of applicationFieldsFor(draft.appRequestType)) {
    const value = (draft[field.key] || '').trim();
    if (field.required && !value) errors[field.key] = `Enter ${field.label.toLowerCase()}.`;
    else if (value.length > field.max) errors[field.key] = `Use up to ${field.max} characters.`;
    else if (field.kind === 'choice' && value && field.choices.indexOf(value) < 0) errors[field.key] = 'Choose a valid option.';
    else if (field.kind === 'date' && value && (!/^\d{4}-\d{2}-\d{2}$/.test(value) || !Number.isFinite(Date.parse(value)) || new Date(value).toISOString().slice(0, 10) !== value)) errors[field.key] = 'Enter a valid date.';
  }
  if (!errors.appReportStart && !errors.appReportEnd && draft.appRequestType === 'REPORT' && draft.appReportStart && draft.appReportEnd && draft.appReportEnd < draft.appReportStart) errors.appReportEnd = 'End date must be on or after start date.';
  return errors;
}

export function applicationDetailsFromRecord(item: ApplicationSupportRecord): ApplicationSupportDetails {
  const details: ApplicationSupportDetails = {};
  applicationFields.forEach(field => {
    const value = item[field.column];
    details[field.key] = typeof value === 'string' ? (field.kind === 'date' ? value.slice(0, 10) : value) : undefined;
  });
  return details;
}
