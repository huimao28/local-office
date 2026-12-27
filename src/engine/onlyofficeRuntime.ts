import type { EditableDocType, RuntimeAssetsStatus } from '@/types/office';

const DEFAULT_OO_BASE = import.meta.env.VITE_ONLYOFFICE_BASE_URL || '/vendor/onlyoffice';
const DEFAULT_X2T_BASE = import.meta.env.VITE_X2T_BASE_URL || '/vendor/x2t';

export function getRuntimeBaseUrls() {
  return {
    onlyofficeBaseUrl: DEFAULT_OO_BASE.replace(/\/$/, ''),
    x2tBaseUrl: DEFAULT_X2T_BASE.replace(/\/$/, ''),
  };
}

/**
 * Probes whether ONLYOFFICE static runtime assets and x2t-wasm have been staged
 * (either via scripts/fetch-runtime-assets.sh or the production multi-stage Dockerfile).
 */
export async function probeRuntimeAssets(): Promise<RuntimeAssetsStatus> {
  const { onlyofficeBaseUrl, x2tBaseUrl } = getRuntimeBaseUrls();

  const [ooOk, x2tOk] = await Promise.all([
    headExists(`${onlyofficeBaseUrl}/web-apps/apps/api/documents/api.js`),
    headExists(`${x2tBaseUrl}/x2t.js`),
  ]);

  return {
    checked: true,
    onlyofficeReady: ooOk,
    x2tReady: x2tOk,
    onlyofficeBaseUrl,
    x2tBaseUrl,
  };
}

async function headExists(url: string): Promise<boolean> {
  try {
    const res = await fetch(url, { method: 'HEAD', cache: 'no-cache' });
    if (!res.ok) return false;
    const ct = res.headers.get('content-type') || '';
    // Avoid false-positives when SPA fallback returns index.html for missing vendor paths
    return !ct.includes('text/html');
  } catch {
    return false;
  }
}

let apiScriptPromise: Promise<void> | null = null;

export function loadOnlyOfficeApiScript(): Promise<void> {
  if (window.DocsAPI) return Promise.resolve();
  if (!apiScriptPromise) {
    const { onlyofficeBaseUrl } = getRuntimeBaseUrls();
    const src = `${onlyofficeBaseUrl}/web-apps/apps/api/documents/api.js`;
    apiScriptPromise = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = src;
      script.async = true;
      script.onload = () => resolve();
      script.onerror = () => reject(new Error(`加载 ONLYOFFICE api.js 失败: ${src}`));
      document.head.appendChild(script);
    });
  }
  return apiScriptPromise;
}

export function mapToOnlyOfficeDocType(type: EditableDocType): 'word' | 'cell' | 'slide' | 'pdf' {
  if (type === 'excel') return 'cell';
  if (type === 'ppt') return 'slide';
  if (type === 'pdf') return 'pdf';
  return 'word';
}

/**
 * Injects our Material 3 Expressive stylesheet into a same-origin ONLYOFFICE editor iframe
 * so the Microsoft Office Ribbon preserves full functionality while adopting M3 Expressive tokens.
 */
export function injectMaterial3SkinIntoIframe(
  iframe: HTMLIFrameElement,
  themeMode: 'light' | 'dark',
  appType: EditableDocType,
): void {
  try {
    const doc = iframe.contentDocument;
    if (!doc) return;
    doc.documentElement.setAttribute('data-m3-theme', themeMode);
    doc.documentElement.setAttribute('data-m3-app', appType);

    // Mirror active M3 Expressive dynamic palette tokens into the iframe
    const parentStyle = window.getComputedStyle(document.documentElement);
    const tokenNames = [
      '--md-primary',
      '--md-on-primary',
      '--md-primary-container',
      '--md-on-primary-container',
      '--md-surface',
      '--md-surface-container-lowest',
      '--md-surface-container-low',
      '--md-surface-container',
      '--md-surface-container-high',
      '--md-surface-container-highest',
      '--md-on-surface',
      '--md-on-surface-variant',
      '--md-outline',
      '--md-outline-variant',
      '--canvas-bg',
    ];
    for (const name of tokenNames) {
      const value = parentStyle.getPropertyValue(name).trim();
      if (value) {
        doc.documentElement.style.setProperty(name, value);
      }
    }

    const skinHref = '/m3-expressive-onlyoffice-skin.css?v=3';
    const existing = doc.getElementById('local-office-m3-skin') as HTMLLinkElement | null;
    if (!existing) {
      const link = doc.createElement('link');
      link.id = 'local-office-m3-skin';
      link.rel = 'stylesheet';
      link.href = skinHref;
      doc.head.appendChild(link);
    } else if (!existing.href.includes('v=3')) {
      existing.href = skinHref;
    }
  } catch {
    // Ignore if iframe is not same-origin yet
  }
}
