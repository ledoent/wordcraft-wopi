// Server-sent events from the shim to its host pages: reloads, conflicts, save results and
// notices the relay can't carry (it only speaks the editor's protocol).

import type { ServerResponse } from 'node:http';

export type HostEvent =
  | { type: 'reload'; reason: string }
  | { type: 'conflict' }
  | { type: 'conflict-resolved' }
  | { type: 'saved'; rev: number }
  | { type: 'save-failed'; message: string; retrying: boolean }
  | { type: 'token-expired' }
  | { type: 'notice'; message: string };

export class EventHub {
  private readonly streams = new Map<string, Set<ServerResponse>>();

  attach(sid: string, res: ServerResponse): void {
    res.writeHead(200, {
      'Content-Type': 'text/event-stream; charset=utf-8',
      'Cache-Control': 'no-store',
      Connection: 'keep-alive',
      'X-Accel-Buffering': 'no',
    });
    res.write(': connected\n\n');
    let set = this.streams.get(sid);
    if (!set) this.streams.set(sid, (set = new Set()));
    set.add(res);
    const ping = setInterval(() => res.write(': ping\n\n'), 25_000);
    ping.unref?.();
    res.on('close', () => {
      clearInterval(ping);
      set.delete(res);
      if (!set.size) this.streams.delete(sid);
    });
  }

  send(sid: string, event: HostEvent): void {
    const data = `event: ${event.type}\ndata: ${JSON.stringify(event)}\n\n`;
    for (const res of this.streams.get(sid) ?? []) res.write(data);
  }

  /** Whether a page of session `sid` is listening now. */
  connected(sid: string): boolean {
    return (this.streams.get(sid)?.size ?? 0) > 0;
  }

  closeAll(): void {
    for (const set of this.streams.values()) for (const res of set) res.end();
    this.streams.clear();
  }
}
