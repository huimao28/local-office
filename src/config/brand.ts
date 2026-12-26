export const BRAND = {
  appName: (import.meta.env.VITE_APP_NAME as string | undefined) || 'Huimao Docs',
  shortMark: 'H',
  tagline: '纯本地离线 Web Office 套件',
  domain: (import.meta.env.VITE_APP_DOMAIN as string | undefined) || 'huimaodocs.com',
} as const;
