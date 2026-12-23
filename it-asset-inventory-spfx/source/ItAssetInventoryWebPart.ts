import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'ItAssetInventoryWebPartStrings';
import ItAssetInventory from './components/ItAssetInventory';
import { IItAssetInventoryProps } from './components/IItAssetInventoryProps';

export interface IItAssetInventoryWebPartProps {
  assetsListName: string;
  auditListName: string;
  reviewListName: string;
  referenceListName: string;
  directoryCacheListName: string;
}

export default class ItAssetInventoryWebPart extends BaseClientSideWebPart<IItAssetInventoryWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IItAssetInventoryProps> = React.createElement(
      ItAssetInventory,
      {
        spHttpClient: this.context.spHttpClient,
        msGraphClientFactory: this.context.msGraphClientFactory,
        webUrl: this.context.pageContext.web.absoluteUrl,
        assetsListName: this.properties.assetsListName || 'IT Assets',
        auditListName: this.properties.auditListName || 'IT Asset Audit Log',
        reviewListName: this.properties.reviewListName || 'IT Asset Import Review',
        referenceListName: this.properties.referenceListName || 'IT Asset Reference Data',
        directoryCacheListName: this.properties.directoryCacheListName || 'Offboarding Directory Cache'
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('assetsListName', { label: 'Assets list name' }),
                PropertyPaneTextField('auditListName', { label: 'Audit log list name' }),
                PropertyPaneTextField('reviewListName', { label: 'Import review list name' }),
                PropertyPaneTextField('referenceListName', { label: 'Reference data list name' })
                ,PropertyPaneTextField('directoryCacheListName', { label: 'Directory cache list name' })
              ]
            }
          ]
        }
      ]
    };
  }
}
