import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { ThemeProvider, IReadonlyTheme } from '@microsoft/sp-component-base';
import { createTheme } from '@fluentui/react';
import ResponsibilityRegister from '../../shared/components/ResponsibilityRegister';
import { OWNERSHIP } from '../../shared/responsibilityRegisters';
import { ResponsibilityRegisterService } from '../../shared/responsibilityRegisterService';

export default class OwnershipRegisterWebPart extends BaseClientSideWebPart<Record<string, never>> {
  private provider!: ThemeProvider;
  private theme: IReadonlyTheme | undefined;
  protected async onInit(): Promise<void> {
    await super.onInit();
    this.provider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
    this.theme = this.provider.tryGetTheme();
    this.provider.themeChangedEvent.add(this, this.handleHostThemeChanged);
  }
  private handleHostThemeChanged(): void { this.theme = this.provider.tryGetTheme(); this.render(); }
  public render(): void {
    ReactDom.render(React.createElement(ResponsibilityRegister, {
      service: new ResponsibilityRegisterService(this.context.spHttpClient, this.context.pageContext.web.absoluteUrl, OWNERSHIP),
      definition: OWNERSHIP,
      theme: this.theme ? createTheme({ palette: this.theme.palette, semanticColors: this.theme.semanticColors }) : undefined
    }), this.domElement);
  }
  protected onDispose(): void {
    this.provider.themeChangedEvent.remove(this, this.handleHostThemeChanged);
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
