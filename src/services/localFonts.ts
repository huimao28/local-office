import type { LocalFontSummary } from '@/types/office';

/**
 * Metric-compatible font substitution map to prevent Word/Excel pagination drift
 * on Googlebook / ChromeOS / Linux when Microsoft core fonts are absent.
 */
export const METRIC_COMPATIBLE_FONT_MAP: Record<string, string> = {
  Arial: 'Arimo',
  'Times New Roman': 'Tinos',
  'Courier New': 'Cousine',
  Calibri: 'Carlito',
  Cambria: 'Caladea',
  'Segoe UI': 'Selawik',
  'Microsoft YaHei': 'Noto Sans SC',
  SimSun: 'Noto Serif SC',
  FangSong: 'Zhuque Fangsong',
  KaiTi: 'LXGW WenKai',
};

export async function inspectLocalFonts(): Promise<LocalFontSummary> {
  if (typeof window === 'undefined' || typeof window.queryLocalFonts !== 'function') {
    return {
      supported: false,
      permissionGranted: false,
      familyCount: 0,
      sampleFamilies: [],
    };
  }

  try {
    const fonts = await window.queryLocalFonts();
    const uniqueFamilies = Array.from(new Set(fonts.map((f) => f.family))).sort();
    return {
      supported: true,
      permissionGranted: true,
      familyCount: uniqueFamilies.length,
      sampleFamilies: uniqueFamilies.slice(0, 12),
    };
  } catch {
    return {
      supported: true,
      permissionGranted: false,
      familyCount: 0,
      sampleFamilies: [],
    };
  }
}
