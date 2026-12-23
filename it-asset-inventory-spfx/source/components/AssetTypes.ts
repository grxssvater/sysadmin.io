export type AssetStatus = 'Active' | 'Unassigned' | 'Returned' | 'Retired' | 'Needs review';

export interface IAsset {
  id?: number;
  assetId: string;
  assetType: string;
  manufacturer: string;
  model: string;
  serialNumber: string;
  deviceId: string;
  platform: string;
  specifications: string;
  assignedTo: string;
  assignedEmail: string;
  subsidiary: string;
  location: string;
  department: string;
  lifecycleStatus: AssetStatus;
  receivedDate: string;
  purchaseDate: string;
  returnDate: string;
  vendor: string;
  remarks: string;
  sourceWorkbook: string;
  sourceSheet: string;
  sourceRow: string;
  modified?: string;
  modifiedBy?: string;
  etag?: string;
}

export interface IAuditEntry { id: number; action: string; summary: string; created: string; actor: string; }
export interface IAssetFilters { query: string; subsidiary: string; location: string; assignedTo: string; assetType: string; platform: string; status: string; model: string; }

export interface IReferenceData {
  subsidiaries: string[];
  locations: string[];
  assetTypes: string[];
  platforms: string[];
  statuses: AssetStatus[];
  vendors: string[];
}
export const assetTypes: string[] = ['Laptop', 'Desktop', 'Monitor', 'Teams room device', 'Router', 'Switch', 'Access point', 'Firewall', 'DVR / camera', 'Biometric / access control', 'Internet service', 'Mobile device', 'Other'];
export const userAssignedTypes: string[] = ['Laptop', 'Desktop', 'Monitor'];
export const statuses: AssetStatus[] = ['Active', 'Unassigned', 'Returned', 'Retired', 'Needs review'];
export const platforms: string[] = ['Windows', 'macOS', 'Linux', 'Network appliance', 'Service', 'Other'];
export const manufacturers: string[] = ['Apple', 'Dell', 'HP', 'Lenovo'];
export const subsidiaries: string[] = ['Example Operations', 'Example Services'];
export const locations: string[] = ['Main office', 'Remote'];

export const windowsProcessors: string[] = ['Core i3', 'Core i5', 'Core i7', 'Core i9', 'Core 3', 'Core 5', 'Core 7', 'Core 9', 'Core Ultra 5', 'Core Ultra 7', 'Core Ultra 9'];
export const windowsRam: string[] = ['4 GB', '8 GB', '16 GB', '24 GB', '32 GB', '48 GB', '64 GB', '96 GB', '128 GB'];
export const windowsStorage: string[] = ['256 GB', '500 GB', '512 GB', '1 TB', '2 TB'];
export const macProcessors: string[] = ['M1', 'M1 Pro', 'M1 Max', 'M2', 'M2 Pro', 'M2 Max', 'M3', 'M3 Pro', 'M3 Max', 'M4', 'M4 Pro', 'M4 Max', 'M5', 'M5 Pro', 'M5 Max', 'M6', 'M6 Pro', 'M6 Max'];
export const macRam: string[] = ['8 GB', '16 GB', '18 GB', '24 GB', '32 GB', '36 GB', '48 GB', '64 GB', '96 GB', '128 GB'];
export const vendors: string[] = ['Example Supplier'];
export const macStorage: string[] = ['256 GB', '500 GB', '512 GB', '1 TB', '2 TB', '4 TB', '8 TB'];
