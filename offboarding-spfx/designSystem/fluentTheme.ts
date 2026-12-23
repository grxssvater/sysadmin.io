import * as React from 'react';
import { createTheme, ITheme } from '@fluentui/react';
import { CAPITAL_SAGE_BRAND, CAPITAL_SAGE_FONTS, CAPITAL_SAGE_NEUTRALS, CAPITAL_SAGE_SEMANTIC } from './tokens';

export function createExampleOrgFluentTheme(): ITheme {
  return createTheme({
    palette: {
      themePrimary: CAPITAL_SAGE_BRAND.primary,
      themeLighterAlt: '#F0F4FB',
      themeLighter: '#D4E0F5',
      themeLight: '#A8C0EA',
      themeTertiary: '#5B84D4',
      themeSecondary: CAPITAL_SAGE_BRAND.secondary,
      themeDarkAlt: CAPITAL_SAGE_BRAND.primaryHover,
      themeDark: CAPITAL_SAGE_BRAND.primaryHover,
      themeDarker: CAPITAL_SAGE_BRAND.primaryDeep,
      neutralLighterAlt: '#F9F8F5',
      neutralLighter: CAPITAL_SAGE_BRAND.canvas,
      neutralLight: CAPITAL_SAGE_BRAND.warmSurface,
      neutralQuaternaryAlt: CAPITAL_SAGE_NEUTRALS.border,
      neutralQuaternary: '#D5D1C8',
      neutralTertiaryAlt: '#B8B5AE',
      neutralTertiary: CAPITAL_SAGE_NEUTRALS.borderStrong,
      neutralSecondary: CAPITAL_SAGE_NEUTRALS.textSecondary,
      neutralPrimary: CAPITAL_SAGE_NEUTRALS.textPrimary,
      black: '#0A0E17',
      white: CAPITAL_SAGE_NEUTRALS.surface,
      accent: CAPITAL_SAGE_BRAND.accent
    },
    defaultFontStyle: { fontFamily: CAPITAL_SAGE_FONTS.body, fontWeight: 400 },
    effects: { roundedCorner2: '6px', roundedCorner4: '8px', roundedCorner6: '12px' },
    semanticColors: {
      bodyBackground: CAPITAL_SAGE_NEUTRALS.surface,
      bodyText: CAPITAL_SAGE_NEUTRALS.textPrimary,
      bodySubtext: CAPITAL_SAGE_NEUTRALS.textSecondary,
      bodyDivider: CAPITAL_SAGE_NEUTRALS.border,
      inputBorder: CAPITAL_SAGE_NEUTRALS.borderStrong,
      inputFocusBorderAlt: CAPITAL_SAGE_BRAND.accent,
      focusBorder: CAPITAL_SAGE_BRAND.accent,
      primaryButtonBackground: CAPITAL_SAGE_BRAND.primary,
      primaryButtonBackgroundHovered: CAPITAL_SAGE_BRAND.primaryHover,
      primaryButtonBackgroundPressed: CAPITAL_SAGE_BRAND.primaryDeep,
      primaryButtonText: CAPITAL_SAGE_NEUTRALS.textOnPrimary,
      errorText: CAPITAL_SAGE_SEMANTIC.error,
      errorBackground: CAPITAL_SAGE_SEMANTIC.errorBg,
      successBackground: CAPITAL_SAGE_SEMANTIC.successBg
    }
  });
}

export function getExampleOrgCssVariables(): React.CSSProperties {
  return {
    '--cs-primary': CAPITAL_SAGE_BRAND.primary,
    '--cs-primary-hover': CAPITAL_SAGE_BRAND.primaryHover,
    '--cs-primary-deep': CAPITAL_SAGE_BRAND.primaryDeep,
    '--cs-secondary': CAPITAL_SAGE_BRAND.secondary,
    '--cs-accent': CAPITAL_SAGE_BRAND.accent,
    '--cs-accent-hover': CAPITAL_SAGE_BRAND.accentHover,
    '--cs-bg': CAPITAL_SAGE_BRAND.canvas,
    '--cs-bg-warm': CAPITAL_SAGE_BRAND.warmSurface,
    '--cs-bg-cool': CAPITAL_SAGE_NEUTRALS.backgroundCool,
    '--cs-surface': CAPITAL_SAGE_NEUTRALS.surface,
    '--cs-surface-dark': CAPITAL_SAGE_NEUTRALS.surfaceDark,
    '--cs-border': CAPITAL_SAGE_NEUTRALS.border,
    '--cs-border-strong': CAPITAL_SAGE_NEUTRALS.borderStrong,
    '--cs-text-primary': CAPITAL_SAGE_NEUTRALS.textPrimary,
    '--cs-text-secondary': CAPITAL_SAGE_NEUTRALS.textSecondary,
    '--cs-text-on-primary': CAPITAL_SAGE_NEUTRALS.textOnPrimary,
    '--cs-text-on-dark-muted': CAPITAL_SAGE_NEUTRALS.textOnDarkMuted,
    '--cs-success': CAPITAL_SAGE_SEMANTIC.success,
    '--cs-success-bg': CAPITAL_SAGE_SEMANTIC.successBg,
    '--cs-success-border': CAPITAL_SAGE_SEMANTIC.successBorder,
    '--cs-warning': CAPITAL_SAGE_SEMANTIC.warning,
    '--cs-warning-bg': CAPITAL_SAGE_SEMANTIC.warningBg,
    '--cs-warning-border': CAPITAL_SAGE_SEMANTIC.warningBorder,
    '--cs-error': CAPITAL_SAGE_SEMANTIC.error,
    '--cs-error-bg': CAPITAL_SAGE_SEMANTIC.errorBg,
    '--cs-error-border': CAPITAL_SAGE_SEMANTIC.errorBorder,
    '--cs-info': CAPITAL_SAGE_SEMANTIC.info,
    '--cs-info-bg': CAPITAL_SAGE_SEMANTIC.infoBg,
    '--cs-info-border': CAPITAL_SAGE_SEMANTIC.infoBorder,
    '--cs-font-display': CAPITAL_SAGE_FONTS.display,
    '--cs-font-body': CAPITAL_SAGE_FONTS.body,
    '--cs-font-mono': CAPITAL_SAGE_FONTS.mono,
    '--cs-control-height': '44px',
    '--cs-card-radius': '12px',
    '--cs-hero-radius': '12px'
  } as unknown as React.CSSProperties;
}
