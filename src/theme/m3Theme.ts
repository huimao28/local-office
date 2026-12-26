import { argbFromHex, hexFromArgb, themeFromSourceColor } from '@material/material-color-utilities';
import type { DocAppType } from '@/types/office';

export type ThemeMode = 'light' | 'dark';

/** Microsoft Office classic brand colors used as Material 3 Expressive dynamic seeds */
export const APP_SEED_HEX: Record<DocAppType, string> = {
  home: '#3559B8',
  word: '#185ABD',
  excel: '#107C41',
  ppt: '#C43E1C',
  pdf: '#B3261E',
};

/**
 * Generates an accessible Material 3 Expressive tonal palette from the active Office app seed
 * and applies CSS custom properties directly onto :root.
 */
export function applyMaterial3ExpressiveTheme(app: DocAppType, mode: ThemeMode): void {
  const root = document.documentElement;
  root.setAttribute('data-app', app);
  root.setAttribute('data-theme', mode);

  const seedHex = APP_SEED_HEX[app];
  const m3Theme = themeFromSourceColor(argbFromHex(seedHex));
  const scheme = mode === 'dark' ? m3Theme.schemes.dark : m3Theme.schemes.light;
  const neutral = m3Theme.palettes.neutral;

  const isDark = mode === 'dark';

  const tokens: Record<string, string> = {
    '--md-primary': hexFromArgb(scheme.primary),
    '--md-on-primary': hexFromArgb(scheme.onPrimary),
    '--md-primary-container': hexFromArgb(scheme.primaryContainer),
    '--md-on-primary-container': hexFromArgb(scheme.onPrimaryContainer),
    '--md-secondary': hexFromArgb(scheme.secondary),
    '--md-secondary-container': hexFromArgb(scheme.secondaryContainer),
    '--md-on-secondary-container': hexFromArgb(scheme.onSecondaryContainer),
    '--md-tertiary': hexFromArgb(scheme.tertiary),
    '--md-tertiary-container': hexFromArgb(scheme.tertiaryContainer),
    '--md-on-surface': hexFromArgb(scheme.onSurface),
    '--md-on-surface-variant': hexFromArgb(scheme.onSurfaceVariant),
    '--md-outline': hexFromArgb(scheme.outline),
    '--md-outline-variant': hexFromArgb(scheme.outlineVariant),

    /* Material 3 Surface Container Tonal Ladder */
    '--md-surface': hexFromArgb(neutral.tone(isDark ? 6 : 98)),
    '--md-surface-container-lowest': hexFromArgb(neutral.tone(isDark ? 4 : 100)),
    '--md-surface-container-low': hexFromArgb(neutral.tone(isDark ? 10 : 96)),
    '--md-surface-container': hexFromArgb(neutral.tone(isDark ? 12 : 94)),
    '--md-surface-container-high': hexFromArgb(neutral.tone(isDark ? 17 : 92)),
    '--md-surface-container-highest': hexFromArgb(neutral.tone(isDark ? 22 : 90)),
    '--canvas-bg': hexFromArgb(neutral.tone(isDark ? 9 : 93)),
    '--paper-bg': isDark ? '#1B1F29' : '#FFFFFF',
    '--paper-text': isDark ? '#ECEEF6' : '#1D1F24',
  };

  for (const [key, value] of Object.entries(tokens)) {
    root.style.setProperty(key, value);
  }

  const themeMeta = document.querySelector('meta[name="theme-color"]');
  if (themeMeta) {
    themeMeta.setAttribute('content', tokens['--md-surface-container']);
  }
}
