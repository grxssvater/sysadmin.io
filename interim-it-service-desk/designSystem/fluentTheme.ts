import * as React from 'react';
import { createTheme, IPalette, ITheme } from '@fluentui/react';
import {
  CAPITAL_SAGE_FONT_FAMILIES,
  CAPITAL_SAGE_MODE_TOKENS,
  CAPITAL_SAGE_NEUTRALS,
  CAPITAL_SAGE_SEMANTIC_COLORS,
  CAPITAL_SAGE_SHADOWS,
  ExampleOrgBrandId,
  ExampleOrgSurfaceMode,
  getExampleOrgBrand
} from './tokens';

const BRAND_LIGHT_RAMPS: Record<ExampleOrgBrandId, {
  themeLighterAlt: string;
  themeLighter: string;
  themeLight: string;
  themeTertiary: string;
}> = {
  holdings: {
    themeLighterAlt: '#F0F4FB',
    themeLighter: '#D4E0F5',
    themeLight: '#A8C0EA',
    themeTertiary: '#5B84D4'
  },
  tiki: {
    themeLighterAlt: '#F1F5FD',
    themeLighter: '#D8E4FA',
    themeLight: '#AFC7F5',
    themeTertiary: '#6390EA'
  },
  homes: {
    themeLighterAlt: '#F6F6F4',
    themeLighter: '#E4E5E1',
    themeLight: '#C8CBC3',
    themeTertiary: '#8E9487'
  },
  agri: {
    themeLighterAlt: '#F3F8F6',
    themeLighter: '#DAEBE4',
    themeLight: '#B3D4C8',
    themeTertiary: '#6AA592'
  },
  health: {
    themeLighterAlt: '#F3F4FA',
    themeLighter: '#DCE0F2',
    themeLight: '#B5BDE4',
    themeTertiary: '#6E7BC4'
  }
};

export function getExampleOrgPalette(brandId: ExampleOrgBrandId = 'holdings'): Partial<IPalette> {
  const brand = getExampleOrgBrand(brandId);
  const ramp = BRAND_LIGHT_RAMPS[brand.id];

  return {
    themePrimary: brand.primary,
    themeLighterAlt: ramp.themeLighterAlt,
    themeLighter: ramp.themeLighter,
    themeLight: ramp.themeLight,
    themeTertiary: ramp.themeTertiary,
    themeSecondary: brand.secondary,
    themeDarkAlt: brand.primaryHover,
    themeDark: brand.primaryHover,
    themeDarker: brand.primaryDeep,
    neutralLighterAlt: '#F9F8F5',
    neutralLighter: brand.canvas,
    neutralLight: brand.warmSurface,
    neutralQuaternaryAlt: CAPITAL_SAGE_NEUTRALS.border,
    neutralQuaternary: '#D5D1C8',
    neutralTertiaryAlt: '#B8B5AE',
    neutralTertiary: CAPITAL_SAGE_NEUTRALS.borderStrong,
    neutralSecondary: CAPITAL_SAGE_NEUTRALS.textSecondary,
    neutralSecondaryAlt: '#3B4659',
    neutralPrimaryAlt: '#263042',
    neutralPrimary: CAPITAL_SAGE_NEUTRALS.textPrimary,
    neutralDark: '#0E1420',
    black: '#0A0E17',
    white: CAPITAL_SAGE_NEUTRALS.surface,
    accent: brand.accent
  };
}

export function createExampleOrgFluentTheme(
  brandId: ExampleOrgBrandId = 'holdings',
  mode: ExampleOrgSurfaceMode = 'workbench'
): ITheme {
  const brand = getExampleOrgBrand(brandId);
  const modeTokens = CAPITAL_SAGE_MODE_TOKENS[mode];

  return createTheme({
    palette: getExampleOrgPalette(brandId),
    defaultFontStyle: {
      fontFamily: CAPITAL_SAGE_FONT_FAMILIES.body,
      fontWeight: 400
    },
    effects: {
      roundedCorner2: '6px',
      roundedCorner4: modeTokens.controlRadius,
      roundedCorner6: modeTokens.cardRadius,
      elevation4: CAPITAL_SAGE_SHADOWS.sm,
      elevation8: CAPITAL_SAGE_SHADOWS.md,
      elevation16: CAPITAL_SAGE_SHADOWS.lg
    },
    semanticColors: {
      bodyBackground: CAPITAL_SAGE_NEUTRALS.surface,
      bodyText: CAPITAL_SAGE_NEUTRALS.textPrimary,
      bodySubtext: CAPITAL_SAGE_NEUTRALS.textSecondary,
      bodyDivider: CAPITAL_SAGE_NEUTRALS.border,
      inputBorder: CAPITAL_SAGE_NEUTRALS.borderStrong,
      inputFocusBorderAlt: brand.accent,
      focusBorder: brand.accent,
      primaryButtonBackground: brand.primary,
      primaryButtonBackgroundHovered: brand.primaryHover,
      primaryButtonBackgroundPressed: brand.primaryDeep,
      primaryButtonText: CAPITAL_SAGE_NEUTRALS.textOnPrimary,
      buttonBackground: CAPITAL_SAGE_NEUTRALS.surface,
      buttonBackgroundHovered: CAPITAL_SAGE_NEUTRALS.backgroundCool,
      buttonBorder: CAPITAL_SAGE_NEUTRALS.borderStrong,
      listItemBackgroundHovered: CAPITAL_SAGE_NEUTRALS.backgroundCool,
      errorText: CAPITAL_SAGE_SEMANTIC_COLORS.error,
      errorBackground: CAPITAL_SAGE_SEMANTIC_COLORS.errorBg,
      warningBackground: CAPITAL_SAGE_SEMANTIC_COLORS.warningBg,
      successBackground: CAPITAL_SAGE_SEMANTIC_COLORS.successBg
    }
  });
}

export function getExampleOrgCssVariables(
  brandId: ExampleOrgBrandId = 'holdings',
  mode: ExampleOrgSurfaceMode = 'workbench'
): React.CSSProperties {
  const brand = getExampleOrgBrand(brandId);
  const modeTokens = CAPITAL_SAGE_MODE_TOKENS[mode];

  const vars: Record<string, string> = {
    '--cs-primary': brand.primary,
    '--cs-primary-hover': brand.primaryHover,
    '--cs-primary-deep': brand.primaryDeep,
    '--cs-secondary': brand.secondary,
    '--cs-accent': brand.accent,
    '--cs-accent-hover': brand.accentHover,
    '--cs-accent-vivid': brand.accentVivid,
    '--cs-accent-soft': brand.accentSoft,
    '--cs-bg': brand.canvas,
    '--cs-bg-warm': brand.warmSurface,
    '--cs-bg-cool': CAPITAL_SAGE_NEUTRALS.backgroundCool,
    '--cs-surface': CAPITAL_SAGE_NEUTRALS.surface,
    '--cs-surface-dark': CAPITAL_SAGE_NEUTRALS.surfaceDark,
    '--cs-border': CAPITAL_SAGE_NEUTRALS.border,
    '--cs-border-strong': CAPITAL_SAGE_NEUTRALS.borderStrong,
    '--cs-text-primary': CAPITAL_SAGE_NEUTRALS.textPrimary,
    '--cs-text-secondary': CAPITAL_SAGE_NEUTRALS.textSecondary,
    '--cs-text-on-primary': CAPITAL_SAGE_NEUTRALS.textOnPrimary,
    '--cs-text-on-dark-muted': CAPITAL_SAGE_NEUTRALS.textOnDarkMuted,
    '--cs-success': CAPITAL_SAGE_SEMANTIC_COLORS.success,
    '--cs-success-bg': CAPITAL_SAGE_SEMANTIC_COLORS.successBg,
    '--cs-success-border': CAPITAL_SAGE_SEMANTIC_COLORS.successBorder,
    '--cs-warning': CAPITAL_SAGE_SEMANTIC_COLORS.warning,
    '--cs-warning-bg': CAPITAL_SAGE_SEMANTIC_COLORS.warningBg,
    '--cs-warning-border': CAPITAL_SAGE_SEMANTIC_COLORS.warningBorder,
    '--cs-error': CAPITAL_SAGE_SEMANTIC_COLORS.error,
    '--cs-error-bg': CAPITAL_SAGE_SEMANTIC_COLORS.errorBg,
    '--cs-error-border': CAPITAL_SAGE_SEMANTIC_COLORS.errorBorder,
    '--cs-info': CAPITAL_SAGE_SEMANTIC_COLORS.info,
    '--cs-info-bg': CAPITAL_SAGE_SEMANTIC_COLORS.infoBg,
    '--cs-info-border': CAPITAL_SAGE_SEMANTIC_COLORS.infoBorder,
    '--cs-font-display': CAPITAL_SAGE_FONT_FAMILIES.display,
    '--cs-font-body': CAPITAL_SAGE_FONT_FAMILIES.body,
    '--cs-font-mono': CAPITAL_SAGE_FONT_FAMILIES.mono,
    '--cs-body-size': modeTokens.bodySize,
    '--cs-button-radius': modeTokens.buttonRadius,
    '--cs-control-radius': modeTokens.controlRadius,
    '--cs-card-radius': modeTokens.cardRadius,
    '--cs-hero-radius': modeTokens.heroRadius,
    '--cs-card-padding': modeTokens.cardPadding,
    '--cs-control-height': modeTokens.controlHeight,
    '--cs-table-row-height': modeTokens.tableRowHeight,
    '--cs-shadow-sm': CAPITAL_SAGE_SHADOWS.sm,
    '--cs-shadow-md': CAPITAL_SAGE_SHADOWS.md,
    '--cs-shadow-lg': CAPITAL_SAGE_SHADOWS.lg,
    '--cs-shadow-bezel': CAPITAL_SAGE_SHADOWS.bezel,
    '--cs-shadow-glow': CAPITAL_SAGE_SHADOWS.glow
  };

  return vars as unknown as React.CSSProperties;
}
