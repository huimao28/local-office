export type RequestMiddleware = (
  request: Request,
) => Response | null | Promise<Response | null>;

export type FetchProxy = typeof fetch & {
  use(middleware: RequestMiddleware): void;
  clearMiddlewares(): void;
};

/**
 * Wraps an editor iframe's `fetch` so DocumentServer API paths (/downloadas/, /upload/, /plugins.json)
 * are handled locally while regular static assets fall through to native fetch / Service Worker cache.
 */
export function createFetchProxy(targetWindow: Window): FetchProxy {
  const middlewares: RequestMiddleware[] = [];
  const baseFetch = targetWindow.fetch.bind(targetWindow);

  const proxy = (async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
    let request: Request;
    try {
      const baseUri = targetWindow.document?.baseURI || window.location.href;
      const resolvedInput =
        typeof input === 'string' || input instanceof URL
          ? new URL(String(input), baseUri).href
          : input;
      request = new Request(resolvedInput, init);
    } catch {
      return baseFetch(input, init);
    }

    for (const mw of middlewares) {
      try {
        const res = await mw(request.clone());
        if (res) return res;
      } catch (err) {
        console.error('[FetchProxy] middleware error:', err);
      }
    }
    return baseFetch(input, init);
  }) as FetchProxy;

  proxy.use = (mw) => {
    middlewares.push(mw);
  };
  proxy.clearMiddlewares = () => {
    middlewares.length = 0;
  };
  return proxy;
}

/**
 * Wraps an editor iframe's `XMLHttpRequest` so ONLYOFFICE's XHR uploads and /downloadas/
 * requests can be intercepted asynchronously and answered with local Blob/JSON responses.
 */
export function createXHRProxy(
  BaseXHR: typeof XMLHttpRequest,
  getBaseURI: () => string,
) {
  const middlewares: RequestMiddleware[] = [];

  class ProxyXMLHttpRequest extends BaseXHR {
    private _method = 'GET';
    private _url = '';
    private _headers = new Headers();
    private _mocked = false;

    static use(mw: RequestMiddleware): void {
      middlewares.push(mw);
    }

    static clearMiddlewares(): void {
      middlewares.length = 0;
    }

    override open(
      method: string,
      url: string | URL,
      async = true,
      username?: string | null,
      password?: string | null,
    ): void {
      this._method = method;
      this._url = String(url);
      this._headers = new Headers();
      this._mocked = false;
      super.open(method, url, async, username ?? undefined, password ?? undefined);
    }

    override setRequestHeader(name: string, value: string): void {
      this._headers.append(name, value);
      if (!this._mocked) {
        super.setRequestHeader(name, value);
      }
    }

    override send(body?: Document | XMLHttpRequestBodyInit | null): void {
      this._tryHandle(body)
        .then((handled) => {
          if (!handled) super.send(body);
        })
        .catch(() => {
          super.send(body);
        });
    }

    private async _tryHandle(body?: Document | XMLHttpRequestBodyInit | null): Promise<boolean> {
      let request: Request;
      try {
        const resolved = new URL(this._url, getBaseURI()).href;
        const init: RequestInit = {
          method: this._method,
          headers: this._headers,
        };
        if (this._method !== 'GET' && this._method !== 'HEAD' && body != null) {
          init.body = body as BodyInit;
        }
        request = new Request(resolved, init);
      } catch {
        return false;
      }

      for (const mw of middlewares) {
        const res = await mw(request.clone());
        if (res) {
          this._mocked = true;
          await this._deliverResponse(res);
          return true;
        }
      }
      return false;
    }

    private async _deliverResponse(res: Response): Promise<void> {
      const bytes = await res.arrayBuffer();
      const text = new TextDecoder().decode(bytes);

      const define = (prop: string, value: unknown) => {
        Object.defineProperty(this, prop, {
          value,
          configurable: true,
        });
      };

      define('status', res.status);
      define('statusText', res.statusText || 'OK');
      define('responseURL', this._url);

      if (this.responseType === 'arraybuffer') {
        define('response', bytes);
      } else if (this.responseType === 'blob') {
        define('response', new Blob([bytes], { type: res.headers.get('content-type') || '' }));
      } else if (this.responseType === 'json') {
        try {
          define('response', JSON.parse(text));
        } catch {
          define('response', null);
        }
      } else {
        define('response', text);
        define('responseText', text);
      }

      define('readyState', 2);
      this.dispatchEvent(new Event('readystatechange'));
      define('readyState', 3);
      this.dispatchEvent(new Event('readystatechange'));
      define('readyState', 4);
      this.dispatchEvent(new Event('readystatechange'));
      this.dispatchEvent(new ProgressEvent('load'));
      this.dispatchEvent(new ProgressEvent('loadend'));
    }
  }

  return ProxyXMLHttpRequest;
}
