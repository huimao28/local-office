type Listener = (...args: unknown[]) => void;

class MiniEmitter {
  private listeners = new Map<string, Set<Listener>>();

  on(event: string, fn: Listener): this {
    let set = this.listeners.get(event);
    if (!set) {
      set = new Set();
      this.listeners.set(event, set);
    }
    set.add(fn);
    return this;
  }

  once(event: string, fn: Listener): this {
    const wrapped: Listener = (...args) => {
      this.off(event, wrapped);
      fn(...args);
    };
    return this.on(event, wrapped);
  }

  off(event: string, fn?: Listener): this {
    if (!fn) {
      this.listeners.delete(event);
      return this;
    }
    this.listeners.get(event)?.delete(fn);
    return this;
  }

  emit(event: string, ...args: unknown[]): boolean {
    const set = this.listeners.get(event);
    if (!set || set.size === 0) return false;
    for (const fn of Array.from(set)) {
      fn(...args);
    }
    return true;
  }
}

/**
 * In-memory Socket.IO-compatible mock socket injected into the ONLYOFFICE iframe
 * as `window.io`. Bridges ONLYOFFICE editor messages directly to LocalDocumentServer
 * with zero network traffic.
 */
export class MockSocket {
  public active = true;
  public connected = false;
  public disconnected = true;
  public recovered = false;
  public id = '';

  public readonly io = {
    setOpenToken: () => {},
    setSessionToken: () => {},
    on: () => {},
    reconnectionAttempts: () => {},
    reconnectionDelay: () => {},
    reconnectionDelayMax: () => {},
    timeout: () => {},
    transports: () => {},
    upgrade: () => {},
    upgradeTransport: () => {},
    upgradeTimeout: () => {},
  };

  private clientEmitter = new MiniEmitter();
  private serverEmitter = new MiniEmitter();
  private onConnectHook?: (socket: MockSocket) => void;

  public readonly server = {
    on: (event: string, fn: Listener) => {
      this.serverEmitter.on(event, fn);
      return this.server;
    },
    off: (event: string, fn?: Listener) => {
      this.serverEmitter.off(event, fn);
      return this.server;
    },
    emit: (event: string, ...args: unknown[]) => {
      this.clientEmitter.emit(event, ...args);
      return this.server;
    },
  };

  constructor(onConnectHook?: (socket: MockSocket) => void) {
    this.onConnectHook = onConnectHook;
    this.connect();
  }

  open(): this {
    return this.connect();
  }

  compress(): this {
    return this;
  }

  connect(): this {
    this.connected = true;
    this.disconnected = false;
    this.id = `local-${Math.random().toString(36).slice(2, 12)}`;
    queueMicrotask(() => {
      this.onConnectHook?.(this);
      this.clientEmitter.emit('connect');
    });
    return this;
  }

  disconnect(): this {
    this.connected = false;
    this.disconnected = true;
    this.clientEmitter.emit('disconnect');
    this.serverEmitter.emit('disconnect');
    return this;
  }

  close(): this {
    return this.disconnect();
  }

  on(event: string, fn: Listener): this {
    this.clientEmitter.on(event, fn);
    return this;
  }

  once(event: string, fn: Listener): this {
    this.clientEmitter.once(event, fn);
    return this;
  }

  off(event: string, fn?: Listener): this {
    this.clientEmitter.off(event, fn);
    return this;
  }

  removeListener(event: string, fn?: Listener): this {
    return this.off(event, fn);
  }

  removeAllListeners(event?: string): this {
    if (event) this.clientEmitter.off(event);
    return this;
  }

  /** Editor sends message to our local mock server */
  emit(event: string, ...args: unknown[]): this {
    this.serverEmitter.emit(event, ...args);
    return this;
  }

  send(...args: unknown[]): this {
    return this.emit('message', ...args);
  }
}

export function createMockIoFactory(onSocketConnect: (socket: MockSocket) => void) {
  const ioFn = (_url?: string, _opts?: Record<string, unknown>) =>
    new MockSocket(onSocketConnect);
  return Object.assign(ioFn, {
    connect: ioFn,
    Socket: MockSocket,
  });
}
