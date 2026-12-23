import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import OffboardingPortal from './components/OffboardingPortal';

export interface IOffboardingPortalWebPartProps { requestListName: string; }

export default class OffboardingPortalWebPart extends BaseClientSideWebPart<IOffboardingPortalWebPartProps> {
  private isDarkTheme = false;
  private graphClient?: MSGraphClientV3;
  protected async onInit(): Promise<void> {
    await super.onInit();
    try {
      this.graphClient = await this.context.msGraphClientFactory.getClient('3');
    } catch (error) {
      // The component has a SharePoint People Picker fallback for this exact
      // condition, so a delayed Graph consent must not prevent rendering.
      console.warn('Microsoft Graph client is unavailable; using the SharePoint directory fallback.', error);
    }
  }
  public render(): void {
    ReactDom.render(React.createElement(OffboardingPortal, {
      graphClient: this.graphClient,
      spHttpClient: this.context.spHttpClient,
      webUrl: this.context.pageContext.web.absoluteUrl,
      requestListName: this.properties.requestListName || 'Offboarding Requests',
      requestedBy: this.context.pageContext.user.email || this.context.pageContext.user.loginName,
      isDarkTheme: this.isDarkTheme
    }), this.domElement);
  }
  protected onThemeChanged(theme: IReadonlyTheme | undefined): void { this.isDarkTheme = !!theme?.isInverted; }
  protected onDispose(): void { ReactDom.unmountComponentAtNode(this.domElement); }
  protected get dataVersion(): Version { return Version.parse('1.0'); }
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return { pages: [{ header: { description: 'Configure the offboarding request destination.' }, groups: [{ groupName: 'Requests', groupFields: [PropertyPaneTextField('requestListName', { label: 'SharePoint request list name' })] }] }] };
  }
}
