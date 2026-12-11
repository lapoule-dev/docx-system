/**
 * WebSocket link from the task pane to the local docx-word-bridge
 * (wss://localhost:47120/addin). The bridge forwards calls from docx-mcp; this
 * module answers them one at a time, in order, and reconnects when the bridge
 * restarts.
 */

import { dispatch, RpcError } from './rpc';

export type BridgeState = 'connecting' | 'connected' | 'disconnected';

export interface BridgeEvents {
  state(state: BridgeState, detail?: string): void;
  call(method: string, ok: boolean, ms: number, detail?: string): void;
}

export interface DocumentInfo {
  url: string;
  name: string;
}

export const DEFAULT_PORT = 47120;
const VERSION = '1';

export class BridgeConnection {
  private socket: WebSocket | null = null;
  private queue: Promise<void> = Promise.resolve();
  private retryMs = 1000;
  private timer: ReturnType<typeof setTimeout> | null = null;
  private stopped = false;

  constructor(
    private readonly port: number,
    private document: DocumentInfo,
    private readonly events: BridgeEvents,
  ) {}

  start(): void {
    this.stopped = false;
    this.connect();
  }

  stop(): void {
    this.stopped = true;
    if (this.timer) clearTimeout(this.timer);
    this.socket?.close();
  }

  /** The document was saved under another name. */
  updateDocument(document: DocumentInfo): void {
    if (document.url === this.document.url) return;
    this.document = document;
    this.send({ type: 'document', document });
  }

  private connect(): void {
    this.events.state('connecting');
    const socket = new WebSocket(`wss://localhost:${this.port}/addin`);
    this.socket = socket;

    socket.onopen = () => {
      this.retryMs = 1000;
      this.send({ type: 'hello', document: this.document, version: VERSION });
      this.events.state('connected');
    };
    socket.onmessage = (event) => this.onMessage(event.data);
    socket.onclose = () => {
      if (this.socket !== socket) return;
      this.socket = null;
      this.events.state('disconnected');
      if (this.stopped) return;
      this.timer = setTimeout(() => this.connect(), this.retryMs);
      this.retryMs = Math.min(this.retryMs * 2, 15000);
    };
    socket.onerror = () => {
      // onclose follows; nothing else to do.
    };
  }

  private send(message: unknown): void {
    if (this.socket?.readyState === WebSocket.OPEN) this.socket.send(JSON.stringify(message));
  }

  private onMessage(data: unknown): void {
    if (typeof data !== 'string') return;
    let message: { type?: string; id?: number; method?: string; params?: unknown };
    try {
      message = JSON.parse(data);
    } catch {
      return;
    }
    if (message.type !== 'call' || typeof message.id !== 'number' || typeof message.method !== 'string') return;
    const { id, method, params } = message;
    // Word.run batches must not interleave: answer calls strictly in order.
    this.queue = this.queue.then(() => this.answer(id, method, params));
  }

  private async answer(id: number, method: string, params: unknown): Promise<void> {
    const started = performance.now();
    try {
      const result = await dispatch(method, params);
      this.send({ type: 'result', id, result: result ?? {} });
      this.events.call(method, true, performance.now() - started);
    } catch (e) {
      const error = e instanceof RpcError ? e : new RpcError('word', String(e));
      this.send({ type: 'error', id, error: { code: error.code, message: error.message } });
      this.events.call(method, false, performance.now() - started, error.message);
    }
  }
}
