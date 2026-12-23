import { MSGraphClientFactory, SPHttpClient } from '@microsoft/sp-http';

export interface IItAssetInventoryProps {
  spHttpClient: SPHttpClient;
  msGraphClientFactory: MSGraphClientFactory;
  webUrl: string;
  assetsListName: string;
  auditListName: string;
  reviewListName: string;
  referenceListName: string;
  directoryCacheListName: string;
}
