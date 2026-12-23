export type CloudProvider = 'HUAWEI' | 'AWS' | 'GCP' | 'LINODE' | 'DIGITALOCEAN' | 'MTN' | 'ONPREM';
export type CloudEnvironment = 'Production' | 'Staging' | 'Development' | 'Sandbox';
export type CloudDuration = 'Permanent' | 'Project' | 'Temporary';
export type InfrastructureDiscipline = 'CLOUDINFRA' | 'DBA' | 'DEVOPS' | 'DEVSECOPS';
export type CloudResourceAction = 'NewResource' | 'ModifyResource' | 'DecommissionResource' | 'DatabaseQuery';

export interface CloudResourceActionOption {
  key: CloudResourceAction;
  text: string;
  description: string;
  iconName: string;
}

export const cloudResourceActions: CloudResourceActionOption[] = [
  {
    key: 'NewResource',
    text: 'New Resource (Spin Up)',
    description: 'Provision a brand new cloud resource, virtual machine, database instance, or cluster.',
    iconName: 'CloudAdd'
  },
  {
    key: 'ModifyResource',
    text: 'Modify Existing Resource',
    description: 'Upgrade, reconfigure, scale (vCPU/RAM/storage), or change settings on an existing active resource.',
    iconName: 'Repair'
  },
  {
    key: 'DecommissionResource',
    text: 'Decommission / Terminate Resource',
    description: 'Decommission, terminate, take down, or release an existing cloud resource to optimize infrastructure costs.',
    iconName: 'Delete'
  },
  {
    key: 'DatabaseQuery',
    text: 'Database Query / Data Extraction (DBA)',
    description: 'Request read-only data extraction, SQL script execution, stored procedure run, or query optimization from Database Administration.',
    iconName: 'Database'
  }
];

export interface InfrastructureDisciplineOption {
  key: InfrastructureDiscipline;
  text: string;
  badgeBg: string;
  badgeColor: string;
  teamCode: string;
}

export const CLOUD_INFRASTRUCTURE_APPROVER_EMAIL = 'operator@example.com';
export const CIO_CLOUD_APPROVER_EMAIL = 'operator@example.com';

export interface WorkloadEngineerInfo {
  leadEmail: string;
  leadName: string;
  mailbox: string;
}

export const WORKLOAD_ENGINEERS_BY_DISCIPLINE: Record<InfrastructureDiscipline, WorkloadEngineerInfo> = {
  CLOUDINFRA: {
    leadEmail: 'operator@example.com',
    leadName: 'Abayomi Onawole',
    mailbox: 'operator@example.com'
  },
  DBA: {
    leadEmail: 'operator@example.com',
    leadName: 'Ayodeji Oladejo',
    mailbox: 'operator@example.com'
  },
  DEVSECOPS: {
    leadEmail: 'operator@example.com',
    leadName: 'V. Osehodion',
    mailbox: 'operator@example.com'
  },
  DEVOPS: {
    leadEmail: 'operator@example.com',
    leadName: 'Adeola Daniel-Oriazowan',
    mailbox: 'operator@example.com'
  }
};

export const infrastructureDisciplines: InfrastructureDisciplineOption[] = [
  { key: 'CLOUDINFRA', text: 'Cloud Infrastructure', badgeBg: '#eef4fb', badgeColor: '#003893', teamCode: 'CLOUDINFRA' },
  { key: 'DBA', text: 'Database Administration (DBA)', badgeBg: '#fef3e6', badgeColor: '#b45309', teamCode: 'DBA' },
  { key: 'DEVOPS', text: 'DevOps & Platform Engineering', badgeBg: '#f0fdf4', badgeColor: '#15803d', teamCode: 'DEVOPS' },
  { key: 'DEVSECOPS', text: 'DevSecOps', badgeBg: '#fdf2f8', badgeColor: '#be185d', teamCode: 'DEVOPS' }
];

export function getDisciplineForResourceType(
  provider?: CloudProvider,
  resourceType?: string,
  action?: CloudResourceAction
): InfrastructureDiscipline {
  // Database query, data extraction, and scripting requests route directly to DBA
  if (action === 'DatabaseQuery') {
    return 'DBA';
  }
  const rt = (resourceType || '').toUpperCase();
  if (rt.includes('QUERY') || rt.includes('DATA_EXTRACT') || rt.includes('SCRIPT_RUN')) {
    return 'DBA';
  }

  // DevOps: application deployments, releases, CI/CD pipelines
  if (rt.includes('DEPLOY') || rt.includes('RELEASE') || rt.includes('PIPELINE') || rt.includes('CICD')) {
    return 'DEVOPS';
  }

  // DevSecOps: security vulnerability scans and cybersecurity compliance audits
  if (rt.includes('VULNERABILITY') || rt.includes('AUDIT_SCAN')) {
    return 'DEVSECOPS';
  }

  // Cloud Infrastructure: all raw compute, database instances (RDS, Cloud SQL, Aurora setup & scaling),
  // object/block storage, cloud firewalls (CFW, WAF, Security Groups), IP allowlisting, DNS, and HCI appliances
  return 'CLOUDINFRA';
}

export interface CloudProviderOption {
  key: CloudProvider;
  text: string;
  badgeColor: string;
  badgeTextColor: string;
}

export const cloudProviders: CloudProviderOption[] = [
  { key: 'HUAWEI', text: 'Huawei Cloud', badgeColor: '#c7000b', badgeTextColor: '#ffffff' },
  { key: 'MTN', text: 'MTN Cloud', badgeColor: '#ffcc00', badgeTextColor: '#000000' },
  { key: 'ONPREM', text: 'On-Premises (Huawei FusionCube HCI)', badgeColor: '#475569', badgeTextColor: '#ffffff' },
  { key: 'AWS', text: 'Amazon Web Services (AWS)', badgeColor: '#ff9900', badgeTextColor: '#111827' },
  { key: 'GCP', text: 'Google Cloud Platform (GCP)', badgeColor: '#4285f4', badgeTextColor: '#ffffff' },
  { key: 'LINODE', text: 'Linode / Akamai Cloud', badgeColor: '#00a95c', badgeTextColor: '#ffffff' },
  { key: 'DIGITALOCEAN', text: 'DigitalOcean', badgeColor: '#0080ff', badgeTextColor: '#ffffff' }
];

export interface CloudResourceTypeOption {
  key: string;
  text: string;
  provider: CloudProvider;
}

export const huaweiResourceTypes: CloudResourceTypeOption[] = [
  { key: 'ECS', text: 'Elastic Cloud Server (ECS) instance', provider: 'HUAWEI' },
  { key: 'CCE', text: 'Cloud Container Engine (CCE) cluster / node pool', provider: 'HUAWEI' },
  { key: 'RDS', text: 'Relational Database Service (RDS) instance', provider: 'HUAWEI' },
  { key: 'OBS', text: 'Object Storage Service (OBS) bucket', provider: 'HUAWEI' },
  { key: 'EVS', text: 'Elastic Volume Service (EVS) disk', provider: 'HUAWEI' },
  { key: 'VPC', text: 'Virtual Private Cloud (VPC) or subnet', provider: 'HUAWEI' },
  { key: 'SG', text: 'Security Group', provider: 'HUAWEI' },
  { key: 'ELB', text: 'Elastic Load Balance (ELB) load balancer', provider: 'HUAWEI' },
  { key: 'DNS', text: 'DNS record', provider: 'HUAWEI' },
  { key: 'CFW', text: 'Cloud Firewall (CFW)', provider: 'HUAWEI' },
  { key: 'SWR', text: 'Software Repository for Container (SWR)', provider: 'HUAWEI' },
  { key: 'OTHER', text: 'Other supported resource', provider: 'HUAWEI' }
];

export const awsResourceTypes: CloudResourceTypeOption[] = [
  { key: 'EC2', text: 'Elastic Compute Cloud (EC2) instance', provider: 'AWS' },
  { key: 'EKS', text: 'Elastic Kubernetes Service (EKS) cluster / node group', provider: 'AWS' },
  { key: 'RDS', text: 'Relational Database Service (RDS / Aurora)', provider: 'AWS' },
  { key: 'S3', text: 'Simple Storage Service (S3) bucket', provider: 'AWS' },
  { key: 'EBS', text: 'Elastic Block Store (EBS) volume', provider: 'AWS' },
  { key: 'VPC', text: 'VPC / Subnet / Security Group', provider: 'AWS' },
  { key: 'ALB', text: 'Application / Network Load Balancer (ALB / NLB)', provider: 'AWS' },
  { key: 'ROUTE53', text: 'Route 53 DNS record', provider: 'AWS' },
  { key: 'OTHER', text: 'Other supported resource', provider: 'AWS' }
];

export const gcpResourceTypes: CloudResourceTypeOption[] = [
  { key: 'GCE', text: 'Compute Engine VM instance', provider: 'GCP' },
  { key: 'GKE', text: 'Google Kubernetes Engine (GKE) cluster / node pool', provider: 'GCP' },
  { key: 'CLOUDSQL', text: 'Cloud SQL instance (PostgreSQL / MySQL)', provider: 'GCP' },
  { key: 'GCS', text: 'Cloud Storage (GCS) bucket', provider: 'GCP' },
  { key: 'PERSISTENT_DISK', text: 'Persistent Disk volume', provider: 'GCP' },
  { key: 'VPC', text: 'VPC Network / Subnet / Firewall rule', provider: 'GCP' },
  { key: 'LOAD_BALANCING', text: 'Cloud Load Balancing', provider: 'GCP' },
  { key: 'CLOUD_DNS', text: 'Cloud DNS record', provider: 'GCP' },
  { key: 'OTHER', text: 'Other supported resource', provider: 'GCP' }
];

export const linodeResourceTypes: CloudResourceTypeOption[] = [
  { key: 'INSTANCE', text: 'Linode Compute Instance', provider: 'LINODE' },
  { key: 'LKE', text: 'Linode Kubernetes Engine (LKE) cluster', provider: 'LINODE' },
  { key: 'DATABASE', text: 'Managed Database cluster', provider: 'LINODE' },
  { key: 'OBJECT_STORAGE', text: 'Object Storage bucket', provider: 'LINODE' },
  { key: 'BLOCK_STORAGE', text: 'Block Storage volume', provider: 'LINODE' },
  { key: 'NODEBALANCER', text: 'NodeBalancer', provider: 'LINODE' },
  { key: 'DNS', text: 'Linode Domain / DNS record', provider: 'LINODE' },
  { key: 'OTHER', text: 'Other supported resource', provider: 'LINODE' }
];

export const digitalOceanResourceTypes: CloudResourceTypeOption[] = [
  { key: 'DROPLET', text: 'Droplet VM instance', provider: 'DIGITALOCEAN' },
  { key: 'DOKS', text: 'DigitalOcean Kubernetes (DOKS) cluster', provider: 'DIGITALOCEAN' },
  { key: 'MANAGED_DB', text: 'Managed Database cluster', provider: 'DIGITALOCEAN' },
  { key: 'SPACES', text: 'Spaces Object Storage bucket', provider: 'DIGITALOCEAN' },
  { key: 'VOLUME', text: 'Volume Block Storage', provider: 'DIGITALOCEAN' },
  { key: 'VPC_FIREWALL', text: 'VPC / Cloud Firewall', provider: 'DIGITALOCEAN' },
  { key: 'LOAD_BALANCER', text: 'Load Balancer', provider: 'DIGITALOCEAN' },
  { key: 'DOMAIN', text: 'Domain / DNS record', provider: 'DIGITALOCEAN' },
  { key: 'OTHER', text: 'Other supported resource', provider: 'DIGITALOCEAN' }
];

export const mtnResourceTypes: CloudResourceTypeOption[] = [
  { key: 'MTN_VM', text: 'Virtual Machine (CaaS Instance)', provider: 'MTN' },
  { key: 'MTN_BARE_METAL', text: 'Bare Metal Dedicated Server', provider: 'MTN' },
  { key: 'MTN_VM_SCALE_SET', text: 'VM Scale Set (Auto-scaling cluster)', provider: 'MTN' },
  { key: 'MTN_BLOCK_STORAGE', text: 'Persistent Block Storage (SSD Volume)', provider: 'MTN' },
  { key: 'MTN_OBJECT_STORAGE', text: 'Object Storage Bucket (Unstructured Data)', provider: 'MTN' },
  { key: 'MTN_SNAPSHOT_BACKUP', text: 'Volume Snapshot / Backup Archive (DRaaS)', provider: 'MTN' },
  { key: 'MTN_VPC', text: 'Virtual Private Cloud (VPC) / Subnet', provider: 'MTN' },
  { key: 'MTN_SECURITY_GROUP', text: 'Security Group / Cloud Firewall Rule', provider: 'MTN' },
  { key: 'MTN_LOAD_BALANCER', text: 'Cloud Load Balancer (ELB)', provider: 'MTN' },
  { key: 'MTN_FLOATING_IP', text: 'Public Floating IP / Elastic IP', provider: 'MTN' },
  { key: 'MTN_VPN_DIRECT_CONNECT', text: 'Hybrid VPN / Direct Connect Gateway', provider: 'MTN' },
  { key: 'OTHER', text: 'Other MTN Cloud Resource', provider: 'MTN' }
];

export const onPremResourceTypes: CloudResourceTypeOption[] = [
  { key: 'FUSIONCUBE_VM', text: 'FusionCube Virtual Machine (FusionSphere / vSphere VM)', provider: 'ONPREM' },
  { key: 'FUSIONCUBE_VDI', text: 'Virtual Desktop Infrastructure (VDI) Instance', provider: 'ONPREM' },
  { key: 'FUSIONCUBE_CONTAINER', text: 'Native Container Host / Cluster Node Pool', provider: 'ONPREM' },
  { key: 'FUSIONCUBE_VOLUME', text: 'Distributed Storage Volume / LUN (NVMe / SAS SSD Pool)', provider: 'ONPREM' },
  { key: 'FUSIONCUBE_BACKUP', text: 'FusionCube Snapshot / Backup Repository', provider: 'ONPREM' },
  { key: 'FUSIONCUBE_DVS', text: 'Distributed Virtual Switch (DVS) / Port Group / VLAN', provider: 'ONPREM' },
  { key: 'FUSIONCUBE_SECURITY', text: 'Virtual Firewall / Microsegmentation Policy', provider: 'ONPREM' },
  { key: 'OTHER', text: 'Other On-Premises HCI Resource', provider: 'ONPREM' }
];

export function getResourceTypesForProvider(provider?: CloudProvider): CloudResourceTypeOption[] {
  switch (provider) {
    case 'HUAWEI': return huaweiResourceTypes;
    case 'MTN': return mtnResourceTypes;
    case 'ONPREM': return onPremResourceTypes;
    case 'AWS': return awsResourceTypes;
    case 'GCP': return gcpResourceTypes;
    case 'LINODE': return linodeResourceTypes;
    case 'DIGITALOCEAN': return digitalOceanResourceTypes;
    default: return [];
  }
}

export const cloudEnvironments: { key: CloudEnvironment; text: string; color: string }[] = [
  { key: 'Production', text: 'Production (Live Workload)', color: '#b3261e' },
  { key: 'Staging', text: 'Staging / Pre-Production', color: '#e65100' },
  { key: 'Development', text: 'Development / QA', color: '#005fb8' },
  { key: 'Sandbox', text: 'Sandbox / Experimental POC', color: '#2e7d32' }
];

export const cloudDurations: { key: CloudDuration; text: string }[] = [
  { key: 'Permanent', text: 'Permanent Infrastructure' },
  { key: 'Project', text: 'Project-Specific (Scheduled decommissioning)' },
  { key: 'Temporary', text: 'Temporary POC / Short-Term Evaluation' }
];

export const defaultRegionsByProvider: Record<CloudProvider, string[]> = {
  HUAWEI: [
    'af-south-1 (Johannesburg)',
    'Nigeria-Lagos (Local Cloud / In-Country)',
    'eu-west-0 (Paris/Dublin)',
    'ap-southeast-1 (Hong Kong)',
    'cn-north-4 (Beijing)'
  ],
  AWS: [
    'af-south-1 (Cape Town)',
    'eu-west-1 (Ireland)',
    'eu-central-1 (Frankfurt)',
    'us-east-1 (N. Virginia)',
    'us-west-2 (Oregon)'
  ],
  GCP: [
    'africa-south1 (Johannesburg)',
    'europe-west1 (Belgium)',
    'europe-west3 (Frankfurt)',
    'us-central1 (Iowa)'
  ],
  LINODE: [
    'eu-west (London)',
    'eu-central (Frankfurt)',
    'us-east (Newark)',
    'us-central (Dallas)',
    'ap-south (Singapore)'
  ],
  DIGITALOCEAN: [
    'lon1 (London)',
    'fra1 (Frankfurt)',
    'ams3 (Amsterdam)',
    'nyc1 (New York)',
    'sgp1 (Singapore)'
  ],
  MTN: [],
  ONPREM: []
};

export interface CloudProvisioningDetails {
  cloudResourceAction?: CloudResourceAction;
  existingResourceName?: string;
  cloudProvider?: CloudProvider;
  cloudResourceType?: string;
  cloudOtherResource?: string;
  cloudEnvironment?: CloudEnvironment;
  cloudRegion?: string;
  cloudSpecs?: string;
  cloudProjectCostCenter?: string;
  cloudDuration?: CloudDuration;
  cloudDurationNotes?: string;
  cloudJustification?: string;
  cloudApproverEmail?: string;
  discipline?: InfrastructureDiscipline;
  priorTicketRef?: string;
  sourceResourceId?: string;
}

export function validateCloudProvisioningDetails(details: CloudProvisioningDetails): Record<string, string> {
  const errors: Record<string, string> = {};

  if ((details.cloudResourceAction === 'ModifyResource' || details.cloudResourceAction === 'DecommissionResource') &&
      (!details.existingResourceName || !details.existingResourceName.trim())) {
    errors.existingResourceName = 'Specify the existing resource name, instance ID, IP, or ARN.';
  } else if (details.existingResourceName && details.existingResourceName.trim().length > 150) {
    errors.existingResourceName = 'Existing resource identifier cannot exceed 150 characters.';
  }

  if (!details.cloudProvider) {
    errors.cloudProvider = 'Select a cloud provider.';
  }

  if (!details.cloudResourceType) {
    errors.cloudResourceType = 'Select a resource type.';
  } else if (details.cloudResourceType === 'OTHER') {
    if (!details.cloudOtherResource || !details.cloudOtherResource.trim()) {
      errors.cloudOtherResource = 'Describe the custom or unlisted resource required.';
    } else if (details.cloudOtherResource.trim().length > 150) {
      errors.cloudOtherResource = 'Resource description cannot exceed 150 characters.';
    }
  }

  if (!details.cloudEnvironment) {
    errors.cloudEnvironment = 'Select the target environment.';
  }

  if (details.cloudRegion && details.cloudRegion.trim().length > 100) {
    errors.cloudRegion = 'Region cannot exceed 100 characters.';
  }

  if (!details.cloudSpecs || !details.cloudSpecs.trim()) {
    errors.cloudSpecs = details.cloudResourceAction === 'DecommissionResource'
      ? 'Provide decommissioning details, data backup retention requirements, or teardown timeline.'
      : details.cloudResourceAction === 'DatabaseQuery'
        ? 'Provide SQL query requirements, target tables, filtering criteria, or script execution details.'
        : 'Provide instance specifications (vCPU, RAM, storage, network or OS).';
  } else if (details.cloudSpecs.trim().length > 1000) {
    errors.cloudSpecs = 'Specifications cannot exceed 1000 characters.';
  }

  if (!details.cloudProjectCostCenter || !details.cloudProjectCostCenter.trim()) {
    errors.cloudProjectCostCenter = 'Specify the project or entity cost center.';
  } else if (details.cloudProjectCostCenter.trim().length > 120) {
    errors.cloudProjectCostCenter = 'Project/Cost Center cannot exceed 120 characters.';
  }

  if (!details.cloudDuration) {
    errors.cloudDuration = 'Select the estimated workload duration.';
  } else if (details.cloudDuration !== 'Permanent' && (!details.cloudDurationNotes || !details.cloudDurationNotes.trim())) {
    errors.cloudDurationNotes = 'Provide expected timeline or decommissioning date for temporary resources.';
  }

  if (!details.cloudJustification || !details.cloudJustification.trim()) {
    errors.cloudJustification = details.cloudResourceAction === 'DecommissionResource'
      ? 'Provide justification for decommissioning (e.g. cost optimization, service retired, workload consolidated).'
      : 'Provide technical and business justification for the resource.';
  } else if (details.cloudJustification.trim().length > 1500) {
    errors.cloudJustification = 'Justification cannot exceed 1500 characters.';
  }

  if (details.cloudApproverEmail && details.cloudApproverEmail.trim()) {
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (!emailRegex.test(details.cloudApproverEmail.trim())) {
      errors.cloudApproverEmail = 'Enter a valid corporate email for the Cloud Approver.';
    }
  }

  if (details.priorTicketRef && details.priorTicketRef.trim()) {
    const ref = details.priorTicketRef.trim();
    if (ref.length > 64 || !/^ITSR-\d{4}-\d{6,}$/i.test(ref)) {
      errors.priorTicketRef = 'Enter a valid prior ticket reference (e.g. ITSR-2026-000012).';
    }
  }

  if (details.sourceResourceId && details.sourceResourceId.trim().length > 160) {
    errors.sourceResourceId = 'Source resource ID cannot exceed 160 characters.';
  }

  return errors;
}

export function serializeCloudProvisioningToDescription(
  details: CloudProvisioningDetails,
  baseDescription?: string
): string {
  const lines: string[] = ['[CLOUD PROVISIONING SPECIFICATION]'];

  if (details.cloudResourceAction) {
    const actionLabel = details.cloudResourceAction === 'ModifyResource'
      ? 'Modify Existing Resource'
      : (details.cloudResourceAction === 'DecommissionResource'
        ? 'Decommission / Terminate Resource'
        : (details.cloudResourceAction === 'DatabaseQuery'
          ? 'Database Query / Data Extraction (DBA)'
          : 'New Resource (Spin Up)'));
    lines.push(`Resource Action: ${actionLabel}`);
  }

  if (details.existingResourceName && details.existingResourceName.trim()) {
    lines.push(`Existing Resource Name: ${details.existingResourceName.trim()}`);
  }

  if (details.cloudProvider) {
    const providerOpt = cloudProviders.find(p => p.key === details.cloudProvider);
    lines.push(`Provider: ${providerOpt ? providerOpt.text : details.cloudProvider} (${details.cloudProvider})`);
  }

  if (details.cloudResourceType) {
    const resourceTypes = getResourceTypesForProvider(details.cloudProvider);
    const opt = resourceTypes.find(r => r.key === details.cloudResourceType);
    const label = opt ? opt.text : details.cloudResourceType;
    lines.push(`Resource Type: ${details.cloudResourceType} - ${label}`);
  }

  const discipline = details.discipline || getDisciplineForResourceType(details.cloudProvider, details.cloudResourceType, details.cloudResourceAction);
  lines.push(`Discipline: ${discipline}`);

  if (details.cloudOtherResource && details.cloudOtherResource.trim()) {
    lines.push(`Other Resource Details: ${details.cloudOtherResource.trim()}`);
  }

  if (details.cloudEnvironment) {
    lines.push(`Environment: ${details.cloudEnvironment}`);
  }

  if (details.cloudRegion && details.cloudRegion.trim()) {
    lines.push(`Region: ${details.cloudRegion.trim()}`);
  }

  if (details.cloudSpecs && details.cloudSpecs.trim()) {
    lines.push(`Specifications: ${details.cloudSpecs.trim().replace(/\r?\n/g, ' ')}`);
  }

  if (details.cloudProjectCostCenter && details.cloudProjectCostCenter.trim()) {
    lines.push(`Project / Cost Center: ${details.cloudProjectCostCenter.trim()}`);
  }

  if (details.cloudDuration) {
    lines.push(`Duration: ${details.cloudDuration}`);
    if (details.cloudDurationNotes && details.cloudDurationNotes.trim()) {
      lines.push(`Duration Details: ${details.cloudDurationNotes.trim()}`);
    }
  }

  const approver = (details.cloudApproverEmail && details.cloudApproverEmail.trim()) || CLOUD_INFRASTRUCTURE_APPROVER_EMAIL;
  lines.push(`Approver: ${approver}`);

  if (details.cloudJustification && details.cloudJustification.trim()) {
    lines.push(`Justification: ${details.cloudJustification.trim().replace(/\r?\n/g, ' ')}`);
  }

  if (details.priorTicketRef && details.priorTicketRef.trim()) {
    lines.push(`Prior Ticket Ref: ${details.priorTicketRef.trim()}`);
  }

  if (details.sourceResourceId && details.sourceResourceId.trim()) {
    lines.push(`Source Resource ID: ${details.sourceResourceId.trim()}`);
  }

  lines.push('[END CLOUD SPECIFICATION]');

  const cleanBase = (baseDescription || '').trim();
  if (cleanBase) {
    return `${lines.join('\n')}\n\n${cleanBase}`;
  }
  return lines.join('\n');
}

export function parseCloudProvisioningFromDescription(
  description?: string
): CloudProvisioningDetails | undefined {
  if (!description || !description.includes('[CLOUD PROVISIONING SPECIFICATION]')) {
    return undefined;
  }

  const specMatch = description.match(/\[CLOUD PROVISIONING SPECIFICATION\]([\s\S]*?)\[END CLOUD SPECIFICATION\]/);
  if (!specMatch) return undefined;

  const content = specMatch[1];
  const details: CloudProvisioningDetails = {};

  const actionMatch = content.match(/Resource Action:\s*([^\n\r]+)/i);
  if (actionMatch) {
    const raw = actionMatch[1].trim().toLowerCase();
    if (raw.includes('decommission') || raw.includes('terminate')) {
      details.cloudResourceAction = 'DecommissionResource';
    } else if (raw.includes('modify')) {
      details.cloudResourceAction = 'ModifyResource';
    } else if (raw.includes('database query') || raw.includes('extraction') || raw.includes('dba')) {
      details.cloudResourceAction = 'DatabaseQuery';
    } else {
      details.cloudResourceAction = 'NewResource';
    }
  }

  const existingMatch = content.match(/Existing Resource Name:\s*([^\n\r]+)/i);
  if (existingMatch) {
    details.existingResourceName = existingMatch[1].trim();
  }

  const providerMatch = content.match(/Provider:\s*(?:[^(]+)\s*\(([A-Z]+)\)/i) || content.match(/Provider:\s*([A-Za-z]+)/i);
  if (providerMatch) {
    const raw = providerMatch[1].trim().toUpperCase() as CloudProvider;
    if (cloudProviders.some(p => p.key === raw)) {
      details.cloudProvider = raw;
    }
  }

  const resourceMatch = content.match(/Resource Type:\s*([A-Z0-9_]+)\s*-\s*([^\n\r]+)/i) || content.match(/Resource Type:\s*([A-Z0-9_]+)/i);
  if (resourceMatch) {
    details.cloudResourceType = resourceMatch[1].trim();
  }

  const otherMatch = content.match(/Other Resource Details:\s*([^\n\r]+)/i);
  if (otherMatch) {
    details.cloudOtherResource = otherMatch[1].trim();
  }

  const envMatch = content.match(/Environment:\s*([^\n\r]+)/i);
  if (envMatch) {
    const raw = envMatch[1].trim() as CloudEnvironment;
    if (['Production', 'Staging', 'Development', 'Sandbox'].indexOf(raw) >= 0) {
      details.cloudEnvironment = raw;
    }
  }

  const regionMatch = content.match(/Region:\s*([^\n\r]+)/i);
  if (regionMatch) {
    details.cloudRegion = regionMatch[1].trim();
  }

  const specsMatch = content.match(/Specifications:\s*([^\n\r]+)/i);
  if (specsMatch) {
    details.cloudSpecs = specsMatch[1].trim();
  }

  const projectMatch = content.match(/Project \/ Cost Center:\s*([^\n\r]+)/i);
  if (projectMatch) {
    details.cloudProjectCostCenter = projectMatch[1].trim();
  }

  const durationMatch = content.match(/Duration:\s*([^\n\r]+)/i);
  if (durationMatch) {
    const raw = durationMatch[1].trim() as CloudDuration;
    if (['Permanent', 'Project', 'Temporary'].indexOf(raw) >= 0) {
      details.cloudDuration = raw;
    }
  }

  const durationNotesMatch = content.match(/Duration Details:\s*([^\n\r]+)/i);
  if (durationNotesMatch) {
    details.cloudDurationNotes = durationNotesMatch[1].trim();
  }

  const approverMatch = content.match(/Approver:\s*([^\n\r]+)/i);
  if (approverMatch) {
    details.cloudApproverEmail = approverMatch[1].trim();
  }

  const justificationMatch = content.match(/Justification:\s*([^\n\r]+)/i);
  if (justificationMatch) {
    details.cloudJustification = justificationMatch[1].trim();
  }

  const priorRefMatch = content.match(/Prior Ticket Ref:\s*([^\n\r]+)/i);
  if (priorRefMatch) {
    details.priorTicketRef = priorRefMatch[1].trim();
  }

  const sourceResMatch = content.match(/Source Resource ID:\s*([^\n\r]+)/i);
  if (sourceResMatch) {
    details.sourceResourceId = sourceResMatch[1].trim();
  }

  const disciplineMatch = content.match(/Discipline:\s*([A-Za-z0-9_]+)/i);
  if (disciplineMatch) {
    const raw = disciplineMatch[1].trim().toUpperCase() as InfrastructureDiscipline;
    if (['CLOUDINFRA', 'DBA', 'DEVOPS', 'DEVSECOPS'].indexOf(raw) >= 0) {
      details.discipline = raw;
    }
  }
  if (!details.discipline && (details.cloudProvider || details.cloudResourceType || details.cloudResourceAction)) {
    details.discipline = getDisciplineForResourceType(details.cloudProvider, details.cloudResourceType, details.cloudResourceAction);
  }

  return details;
}
