import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import InstitutionalMemoryDashboard from './components/InstitutionalMemoryDashboard';
import { IInstitutionalMemoryDashboardProps } from './components/IInstitutionalMemoryDashboardProps';

export interface IInstitutionalMemoryDashboardWebPartProps {
  configurationListTitle: string;
}

export default class InstitutionalMemoryDashboardWebPart extends BaseClientSideWebPart<IInstitutionalMemoryDashboardWebPartProps> {
  public render(): void {
    const element: React.ReactElement<IInstitutionalMemoryDashboardProps> = React.createElement(InstitutionalMemoryDashboard, {
      spHttpClient: this.context.spHttpClient,
      webUrl: this.context.pageContext.web.absoluteUrl,
      configurationListTitle: this.properties.configurationListTitle || 'Institutional Memory Reporting Configuration'
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void { ReactDom.unmountComponentAtNode(this.domElement); }
  protected get dataVersion(): Version { return Version.parse('1.0'); }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return { pages: [{ header: { description: 'Governance dashboard data source' }, groups: [{
      groupName: 'Reporting configuration', groupFields: [PropertyPaneTextField('configurationListTitle', { label: 'Configuration list title' })]
    }] }] };
  }
}
