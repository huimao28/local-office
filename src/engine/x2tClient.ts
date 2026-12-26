import type { X2tConvertRequest, X2tConvertResponse } from './types';

class X2tConverterClient {
  private worker: Worker | null = null;
  private pending = new Map<
    string,
    { resolve: (res: X2tConvertResponse) => void; reject: (err: Error) => void }
  >();

  private ensureWorker(): Worker {
    if (!this.worker) {
      this.worker = new Worker(new URL('./x2t.worker.ts', import.meta.url), {
        type: 'module',
      });
      const baseUrl = import.meta.env.VITE_X2T_BASE_URL || '/vendor/x2t';
      const absoluteBase = baseUrl.startsWith('http')
        ? baseUrl
        : `${window.location.origin}${baseUrl.startsWith('/') ? '' : '/'}${baseUrl}`;
      this.worker.postMessage({ type: 'init', baseUrl: absoluteBase });

      this.worker.onmessage = (event: MessageEvent<X2tConvertResponse>) => {
        const res = event.data;
        const entry = this.pending.get(res.id);
        if (!entry) return;
        this.pending.delete(res.id);
        if (res.ok) entry.resolve(res);
        else entry.reject(new Error(res.error || 'x2t 转换失败'));
      };

      this.worker.onerror = (err) => {
        for (const [, entry] of this.pending) {
          entry.reject(new Error(err.message || 'x2t Worker 异常'));
        }
        this.pending.clear();
      };
    }
    return this.worker;
  }

  convert(params: Omit<X2tConvertRequest, 'id'>): Promise<X2tConvertResponse> {
    const worker = this.ensureWorker();
    const id = `x2t-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
    const copy = params.data.slice(0);
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      worker.postMessage(
        {
          type: 'convert',
          payload: { ...params, id, data: copy },
        },
        [copy],
      );
    });
  }
}

export const x2tClient = new X2tConverterClient();
