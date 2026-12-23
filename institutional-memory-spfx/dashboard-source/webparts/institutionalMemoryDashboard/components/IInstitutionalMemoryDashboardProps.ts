import { SPHttpClient } from '@microsoft/sp-http';

export interface IInstitutionalMemoryDashboardProps {
  spHttpClient: SPHttpClient;
  webUrl: string;
  configurationListTitle: string;
}
