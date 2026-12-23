export const DATA_HANDLING_ACTIVITIES = [
  'Access',
  'Extraction',
  'Copying',
  'Transfer / Migration',
  'Replication',
  'Restoration',
  'Testing / Development Use',
  'Storage',
  'Sharing / Disclosure',
  'Other'
] as const;

export const DATA_CLASSIFICATIONS = ['Public', 'Internal', 'Confidential', 'Restricted'] as const;

export const DATA_NATURES = ['Personal', 'Financial', 'Customer', 'Employee', 'Business', 'Other'] as const;

export const DATA_HANDLING_CISO = { name: 'Lanre Banjo', email: 'operator@example.com', role: 'CISO' } as const;
export const DATA_HANDLING_GCIO = { name: 'Segun Sanusi', email: 'operator@example.com', role: 'GCIO' } as const;

export interface DataHandlingApprovalRecord {
  role: 'System Owner' | 'Data Owner' | 'CISO' | 'GCIO';
  approverName: string;
  approverEmail: string;
  decision: 'Pending' | 'Approved' | 'Rejected';
  conditions?: string;
  decidedAt?: string;
}

export interface DataHandlingDetails {
  businessUnit: string;
  systemOwnerName: string;
  systemOwnerEmail: string;
  dataOwnerName: string;
  dataOwnerEmail: string;
  purpose: string;
  businessJustification: string;

  activities: string[];
  otherActivity?: string;
  sourceSystem: string;
  destinationSystem: string;
  databaseDataset: string;
  dataClassification: string;
  dataNatures: string[];
  otherDataNature?: string;
  thirdPartyInvolved: 'Yes' | 'No';
  thirdPartyDetails?: string;
  intendedRecipients: string;
  expectedDuration: string;
  expectedRetention: string;

  prodDataNecessary: 'Yes' | 'No';
  prodDataJustification?: string;
  maskedDataUsable: 'Yes' | 'No';
  maskedDataExplanation?: string;
  accessRestricted: 'Yes' | 'No';
  encryptionApplied: 'Yes' | 'No';
  monitoringEstablished: 'Yes' | 'No';
  disposalDefined: 'Yes' | 'No';
  identifiedRisks: string;

  approvals?: DataHandlingApprovalRecord[];
}

export const DATA_HANDLING_MARKER = '---DATA_HANDLING_JSON---';

const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export function emptyDataHandlingDetails(): DataHandlingDetails {
  return {
    businessUnit: '',
    systemOwnerName: '',
    systemOwnerEmail: '',
    dataOwnerName: '',
    dataOwnerEmail: '',
    purpose: '',
    businessJustification: '',
    activities: [],
    otherActivity: '',
    sourceSystem: '',
    destinationSystem: '',
    databaseDataset: '',
    dataClassification: 'Confidential',
    dataNatures: [],
    otherDataNature: '',
    thirdPartyInvolved: 'No',
    thirdPartyDetails: '',
    intendedRecipients: '',
    expectedDuration: '',
    expectedRetention: '',
    prodDataNecessary: 'Yes',
    prodDataJustification: '',
    maskedDataUsable: 'No',
    maskedDataExplanation: '',
    accessRestricted: 'Yes',
    encryptionApplied: 'Yes',
    monitoringEstablished: 'Yes',
    disposalDefined: 'Yes',
    identifiedRisks: ''
  };
}

export function validateDataHandlingDetails(details: Partial<DataHandlingDetails>): Record<string, string> {
  const errors: Record<string, string> = {};
  if (!details.businessUnit?.trim()) errors.businessUnit = 'Enter the requesting business unit or department.';
  if (!details.systemOwnerEmail?.trim() || !EMAIL_RE.test(details.systemOwnerEmail.trim())) {
    errors.systemOwnerEmail = 'Enter a valid email for the Responsible System / Application Owner.';
  }
  if (!details.dataOwnerEmail?.trim() || !EMAIL_RE.test(details.dataOwnerEmail.trim())) {
    errors.dataOwnerEmail = 'Enter a valid email for the Data Owner / Authorised Data Custodian.';
  }
  if (!details.purpose?.trim()) errors.purpose = 'Describe the purpose of the request.';
  if (!details.businessJustification?.trim()) errors.businessJustification = 'Provide the business justification.';
  if (!details.activities || details.activities.length === 0) errors.activities = 'Select at least one nature of activity.';
  if ((details.activities || []).indexOf('Other') >= 0 && !details.otherActivity?.trim()) {
    errors.otherActivity = 'Specify the other activity.';
  }
  if (!details.sourceSystem?.trim()) errors.sourceSystem = 'Identify the source system and environment.';
  if (!details.databaseDataset?.trim()) errors.databaseDataset = 'Identify the database, dataset, or records involved.';
  if (!details.dataClassification?.trim()) errors.dataClassification = 'Select the data classification.';
  if (!details.dataNatures || details.dataNatures.length === 0) errors.dataNatures = 'Select at least one nature of data.';
  if ((details.dataNatures || []).indexOf('Other') >= 0 && !details.otherDataNature?.trim()) {
    errors.otherDataNature = 'Specify the other nature of data.';
  }
  if (details.thirdPartyInvolved === 'Yes' && !details.thirdPartyDetails?.trim()) {
    errors.thirdPartyDetails = 'Specify the external service provider or third party.';
  }
  if (!details.intendedRecipients?.trim()) errors.intendedRecipients = 'Identify the intended users or recipients.';
  if (!details.expectedDuration?.trim()) errors.expectedDuration = 'Specify the expected duration of use.';
  if (!details.expectedRetention?.trim()) errors.expectedRetention = 'Specify the expected retention period.';
  if (details.prodDataNecessary === 'Yes' && !details.prodDataJustification?.trim()) {
    errors.prodDataJustification = 'Justify why Production data is necessary.';
  }
  if (details.maskedDataUsable === 'No' && !details.maskedDataExplanation?.trim()) {
    errors.maskedDataExplanation = 'Explain why masked, anonymised, or synthetic data cannot be used.';
  }
  if (!details.identifiedRisks?.trim()) errors.identifiedRisks = 'Identify key risks and additional safeguards.';
  return errors;
}

export function serializeDataHandlingToDescription(details: DataHandlingDetails): string {
  const payload: DataHandlingDetails = {
    ...details,
    systemOwnerEmail: details.systemOwnerEmail.trim().toLowerCase(),
    dataOwnerEmail: details.dataOwnerEmail.trim().toLowerCase(),
    approvals: details.approvals || [
      { role: 'System Owner', approverName: details.systemOwnerName.trim() || details.systemOwnerEmail.trim(), approverEmail: details.systemOwnerEmail.trim().toLowerCase(), decision: 'Pending' },
      { role: 'Data Owner', approverName: details.dataOwnerName.trim() || details.dataOwnerEmail.trim(), approverEmail: details.dataOwnerEmail.trim().toLowerCase(), decision: 'Pending' },
      { role: 'CISO', approverName: DATA_HANDLING_CISO.name, approverEmail: DATA_HANDLING_CISO.email, decision: 'Pending' },
      { role: 'GCIO', approverName: DATA_HANDLING_GCIO.name, approverEmail: DATA_HANDLING_GCIO.email, decision: 'Pending' }
    ]
  };
  const summary = [
    'Production Data Handling Authorisation Request (CSTL-IT GOV-FRM v1.0)',
    `Business Unit: ${payload.businessUnit}`,
    `Activity: ${payload.activities.join(', ')}${payload.otherActivity ? ` (${payload.otherActivity})` : ''}`,
    `Source: ${payload.sourceSystem} -> Destination: ${payload.destinationSystem || 'N/A'}`,
    `Database/Dataset: ${payload.databaseDataset} | Classification: ${payload.dataClassification}`,
    `Purpose: ${payload.purpose}`,
    '',
    DATA_HANDLING_MARKER,
    JSON.stringify(payload)
  ].join('\n');
  return summary;
}

export function parseDataHandlingFromDescription(description?: string): DataHandlingDetails | undefined {
  if (!description) return undefined;
  const idx = description.indexOf(DATA_HANDLING_MARKER);
  if (idx < 0) return undefined;
  const raw = description.slice(idx + DATA_HANDLING_MARKER.length).trim();
  try {
    const parsed = JSON.parse(raw) as DataHandlingDetails;
    if (parsed && typeof parsed.businessUnit === 'string' && typeof parsed.sourceSystem === 'string') {
      return parsed;
    }
  } catch {
    return undefined;
  }
  return undefined;
}
