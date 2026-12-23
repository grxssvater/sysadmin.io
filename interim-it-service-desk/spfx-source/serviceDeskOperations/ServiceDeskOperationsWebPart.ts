import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import ServiceDeskOperations from './components/ServiceDeskOperations';
import { SharePointTicketService } from '../serviceDesk/services/SharePointTicketService';
import { IServiceDeskOperationsProps } from './components/IServiceDeskOperationsProps';

export interface IServiceDeskOperationsWebPartProps {
  description: string;
}

export default class ServiceDeskOperationsWebPart extends BaseClientSideWebPart<IServiceDeskOperationsWebPartProps> {
  private _ticketService: SharePointTicketService | undefined;
  private _root: Root | undefined;

  public render(): void {
    if (!this._ticketService) {
      this._ticketService = new SharePointTicketService(
        this.context.spHttpClient,
        this.context.pageContext.web.absoluteUrl,
        this.context.pageContext.legacyPageContext.userId,
        this.context.pageContext.user.email || this.context.pageContext.user.loginName
      );
    }

    const element = React.createElement<IServiceDeskOperationsProps>(ServiceDeskOperations, {
      description: this.properties.description,
      ticketService: this._ticketService,
      userDisplayName: this.context.pageContext.user.displayName,
      currentUserEmail: this.context.pageContext.user.email || this.context.pageContext.user.loginName
    });

    if (!this._root) this._root = createRoot(this.domElement);
    this._root.render(element);
  }

  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    if (!theme?.semanticColors) return;
    const colors = theme.semanticColors;
    this.domElement.style.setProperty('--desk-text', colors.bodyText || '#242424');
    this.domElement.style.setProperty('--desk-background', colors.bodyBackground || '#ffffff');
    this.domElement.style.setProperty('--desk-secondary', colors.bodySubtext || '#605e5c');
    this.domElement.style.setProperty('--desk-border', colors.variantBorder || '#e1dfdd');
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          groups: [
            {
              groupName: 'Display Settings',
              groupFields: [
                PropertyPaneTextField('description', {
                  label: 'Operations Desk Heading'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
