export type ExampleOrgBrandId = 'holdings';
export type ExampleOrgSurfaceMode = 'workbench';

export const CAPITAL_SAGE_BRAND = {
  primary: '#0A2E7A',
  primaryHover: '#072159',
  primaryDeep: '#061A44',
  secondary: '#1246B5',
  accent: '#C44306',
  accentHover: '#A63804',
  canvas: '#F7F6F2',
  warmSurface: '#EFECE4'
} as const;

export const CAPITAL_SAGE_NEUTRALS = {
  surface: '#FFFFFF',
  surfaceDark: '#14171F',
  backgroundCool: '#F4F6FA',
  border: '#E2DFD7',
  borderStrong: '#8C95A4',
  textPrimary: '#141C2B',
  textSecondary: '#4E5A6E',
  textOnPrimary: '#FFFFFF',
  textOnDarkMuted: '#D2DBE9'
} as const;

export const CAPITAL_SAGE_SEMANTIC = {
  success: '#166534', successBg: '#E6F4EC', successBorder: '#B7E1C7',
  warning: '#854D0E', warningBg: '#FEF5E7', warningBorder: '#F5D69B',
  error: '#B42318', errorBg: '#FEECEB', errorBorder: '#F8B9B4',
  info: '#0B4A99', infoBg: '#EBF2FC', infoBorder: '#B9D3F8'
} as const;

export const CAPITAL_SAGE_FONTS = {
  display: "'Poppins', 'Segoe UI Variable Display', 'Segoe UI', -apple-system, BlinkMacSystemFont, Arial, sans-serif",
  body: "'Poppins', 'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, Arial, sans-serif",
  mono: "'JetBrains Mono', 'Cascadia Mono', Consolas, monospace"
} as const;
