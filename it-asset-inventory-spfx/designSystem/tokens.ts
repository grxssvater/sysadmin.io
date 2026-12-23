export type ExampleOrgBrandId = 'holdings' | 'tiki' | 'homes' | 'agri' | 'health';

export type ExampleOrgSurfaceMode = 'portal' | 'workbench';

export interface IExampleOrgBrandPreset {
  readonly id: ExampleOrgBrandId;
  readonly label: string;
  readonly sector: string;
  readonly primary: string;
  readonly primaryHover: string;
  readonly primaryDeep: string;
  readonly secondary: string;
  readonly accent: string;
  readonly accentHover: string;
  readonly accentVivid: string;
  readonly accentSoft: string;
  readonly canvas: string;
  readonly warmSurface: string;
}

export interface IExampleOrgSemanticColors {
  readonly success: string;
  readonly successBg: string;
  readonly successBorder: string;
  readonly warning: string;
  readonly warningBg: string;
  readonly warningBorder: string;
  readonly error: string;
  readonly errorBg: string;
  readonly errorBorder: string;
  readonly info: string;
  readonly infoBg: string;
  readonly infoBorder: string;
}

export interface IExampleOrgNeutralColors {
  readonly background: string;
  readonly backgroundWarm: string;
  readonly backgroundCool: string;
  readonly surface: string;
  readonly surfaceElevated: string;
  readonly surfaceDark: string;
  readonly border: string;
  readonly borderStrong: string;
  readonly textPrimary: string;
  readonly textSecondary: string;
  readonly textOnPrimary: string;
  readonly textOnDarkMuted: string;
}

export interface IExampleOrgModeTokens {
  readonly bodySize: string;
  readonly buttonRadius: string;
  readonly controlRadius: string;
  readonly cardRadius: string;
  readonly heroRadius: string;
  readonly cardPadding: string;
  readonly controlHeight: string;
  readonly tableRowHeight: string;
}

export const CAPITAL_SAGE_BRANDS: Record<ExampleOrgBrandId, IExampleOrgBrandPreset> = {
  holdings: {
    id: 'holdings',
    label: 'ExampleOrg Holdings',
    sector: 'Parent Group & Corporate Intranet',
    primary: '#0A2E7A',
    primaryHover: '#072159',
    primaryDeep: '#061A44',
    secondary: '#1246B5',
    accent: '#C44306',
    accentHover: '#A63804',
    accentVivid: '#F26513',
    accentSoft: '#FFF2EB',
    canvas: '#F7F6F2',
    warmSurface: '#EFECE4'
  },
  tiki: {
    id: 'tiki',
    label: 'Tiki by ExampleOrg',
    sector: 'Fintech & Cross-Border Remittance',
    primary: '#0C329E',
    primaryHover: '#082478',
    primaryDeep: '#071F66',
    secondary: '#1B4ED8',
    accent: '#C44306',
    accentHover: '#A63804',
    accentVivid: '#FA6400',
    accentSoft: '#EDF2FF',
    canvas: '#F5F7FC',
    warmSurface: '#EFECE4'
  },
  homes: {
    id: 'homes',
    label: 'Homes & Co',
    sector: 'Retail, Commerce & Lifestyle',
    primary: '#23281E',
    primaryHover: '#151912',
    primaryDeep: '#1A1E16',
    secondary: '#3F4736',
    accent: '#C24114',
    accentHover: '#9F340F',
    accentVivid: '#EB5A28',
    accentSoft: '#E9E8DC',
    canvas: '#F7F5EE',
    warmSurface: '#E9E8DC'
  },
  agri: {
    id: 'agri',
    label: 'Agribusiness & FMCG',
    sector: 'Agriculture, Processing & Export',
    primary: '#1F473A',
    primaryHover: '#16352B',
    primaryDeep: '#102820',
    secondary: '#2D6351',
    accent: '#B84A0E',
    accentHover: '#953B0A',
    accentVivid: '#E8631C',
    accentSoft: '#EAF3EE',
    canvas: '#F6F7F4',
    warmSurface: '#EFECE4'
  },
  health: {
    id: 'health',
    label: 'Healthcare & Wellness',
    sector: 'Clinical Services & Diagnostics',
    primary: '#2D356B',
    primaryHover: '#202752',
    primaryDeep: '#171C3D',
    secondary: '#434E96',
    accent: '#C44306',
    accentHover: '#A63804',
    accentVivid: '#F26513',
    accentSoft: '#ECEFFA',
    canvas: '#F6F7FB',
    warmSurface: '#EFECE4'
  }
};

export const CAPITAL_SAGE_NEUTRALS: IExampleOrgNeutralColors = {
  background: '#F7F6F2',
  backgroundWarm: '#EFECE4',
  backgroundCool: '#F4F6FA',
  surface: '#FFFFFF',
  surfaceElevated: '#FFFFFF',
  surfaceDark: '#14171F',
  border: '#E2DFD7',
  borderStrong: '#8C95A4',
  textPrimary: '#141C2B',
  textSecondary: '#4E5A6E',
  textOnPrimary: '#FFFFFF',
  textOnDarkMuted: '#B8C4D9'
};

export const CAPITAL_SAGE_SEMANTIC_COLORS: IExampleOrgSemanticColors = {
  success: '#166534',
  successBg: '#E6F4EC',
  successBorder: '#B7E1C7',
  warning: '#854D0E',
  warningBg: '#FEF5E7',
  warningBorder: '#F5D69B',
  error: '#B42318',
  errorBg: '#FEECEB',
  errorBorder: '#F8B9B4',
  info: '#0B4A99',
  infoBg: '#EBF2FC',
  infoBorder: '#B9D3F8'
};

export const CAPITAL_SAGE_FONT_FAMILIES = {
  display: "'Poppins', 'Segoe UI Variable Display', 'Segoe UI', -apple-system, BlinkMacSystemFont, Arial, sans-serif",
  body: "'Poppins', 'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, Arial, sans-serif",
  mono: "'JetBrains Mono', 'Cascadia Mono', 'SFMono-Regular', Consolas, monospace"
} as const;

export const CAPITAL_SAGE_SPACING = {
  0: '0',
  1: '0.25rem',
  2: '0.5rem',
  3: '0.75rem',
  4: '1rem',
  5: '1.25rem',
  6: '1.5rem',
  8: '2rem',
  10: '2.5rem',
  12: '3rem',
  16: '4rem',
  20: '5rem'
} as const;

export const CAPITAL_SAGE_SHADOWS = {
  sm: '0 1px 2px rgba(10, 46, 122, 0.05), 0 1px 3px rgba(20, 28, 43, 0.04)',
  md: '0 8px 24px -4px rgba(10, 46, 122, 0.08), 0 2px 6px -1px rgba(20, 28, 43, 0.04)',
  lg: '0 20px 44px -10px rgba(6, 26, 68, 0.16), 0 4px 12px -2px rgba(20, 28, 43, 0.06)',
  bezel: '0 0 0 8px rgba(255, 255, 255, 0.14), 0 24px 48px rgba(6, 26, 68, 0.28)',
  glow: '0 0 0 3px rgba(196, 67, 6, 0.28)'
} as const;

export const CAPITAL_SAGE_MODE_TOKENS: Record<ExampleOrgSurfaceMode, IExampleOrgModeTokens> = {
  portal: {
    bodySize: '1rem',
    buttonRadius: '9999px',
    controlRadius: '8px',
    cardRadius: '16px',
    heroRadius: '24px',
    cardPadding: '1.5rem',
    controlHeight: '44px',
    tableRowHeight: '60px'
  },
  workbench: {
    bodySize: '0.9375rem',
    buttonRadius: '8px',
    controlRadius: '8px',
    cardRadius: '12px',
    heroRadius: '12px',
    cardPadding: '1.25rem',
    controlHeight: '40px',
    tableRowHeight: '56px'
  }
};

export function getExampleOrgBrand(brandId: ExampleOrgBrandId = 'holdings'): IExampleOrgBrandPreset {
  return CAPITAL_SAGE_BRANDS[brandId] || CAPITAL_SAGE_BRANDS.holdings;
}
