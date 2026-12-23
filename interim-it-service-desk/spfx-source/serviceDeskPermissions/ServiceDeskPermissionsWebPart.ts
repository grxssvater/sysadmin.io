import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import PermissionsPanel from './components/PermissionsPanel';
import { PermissionService } from './services/PermissionService';
import { SharePointTicketService } from '../serviceDesk/services/SharePointTicketService';

export default class ServiceDeskPermissionsWebPart extends BaseClientSideWebPart<Record<string, never>> {
  private root: Root | undefined;
  private service: PermissionService | undefined;
  private directory: SharePointTicketService | undefined;
  public render(): void {
    if (!this.service) this.service = new PermissionService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl);
    if (!this.directory) this.directory = new SharePointTicketService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl, this.context.pageContext.legacyPageContext.userId);
    if (!this.root) this.root = createRoot(this.domElement);
    this.root.render(React.createElement(PermissionsPanel, { service: this.service, directory: this.directory }));
  }
  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    if (!theme?.semanticColors) return;
    this.domElement.style.setProperty('--desk-text', theme.semanticColors.bodyText || '#242424');
    this.domElement.style.setProperty('--desk-background', theme.semanticColors.bodyBackground || '#ffffff');
    this.domElement.style.setProperty('--desk-secondary', theme.semanticColors.bodySubtext || '#605e5c');
    this.domElement.style.setProperty('--desk-border', theme.semanticColors.variantBorder || '#e1dfdd');
    this.domElement.style.setProperty('--desk-accent', theme.palette?.themePrimary || '#003893');
  }
  protected onDispose(): void { this.root?.unmount(); }
}
