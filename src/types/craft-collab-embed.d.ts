// Types for the parts of craft-collab-embed's relay the shim uses (the package ships types for
// its browser SDK only). See ledoent/craft-collab-embed relay/server.mjs and relay/token.mjs.

declare module 'craft-collab-embed/relay/server.mjs' {
  import type { Server } from 'node:http';

  export interface RelayPerson {
    client: string;
    sub: string;
    name: string;
    role: 'edit' | 'suggest' | 'comment' | 'view';
    color: number;
  }

  export interface RelayRoomInfo {
    rev: number;
    savedRev: number;
    lastSaved: string | null;
    hasSnapshot: boolean;
    people: RelayPerson[];
  }

  export type RelayEvent = { event: string; app: string; doc: string } & Record<string, unknown>;

  export interface Relay {
    readonly port: number | undefined;
    inspect(app: string, doc: string): Promise<RelayRoomInfo | null>;
    kick(app: string, doc: string, sub: string): number;
    closeAll(app: string, doc: string): number;
    dropRoom(app: string, doc: string): Promise<boolean>;
    loadedRooms(): string[];
    close(): Promise<void>;
  }

  export function createRelay(options: {
    secret: string;
    dataDir: string;
    server?: Server;
    port?: number;
    host?: string;
    path?: string;
    apiKey?: string;
    limits?: Record<string, unknown>;
    onEvent?: (event: RelayEvent) => void;
  }): Promise<Relay>;
}

declare module 'craft-collab-embed/relay/token.mjs' {
  export function issueToken(
    secret: string,
    claims: { doc: string; sub: string; name: string; role: 'edit' | 'suggest' | 'comment' | 'view'; app?: 'docs' | 'sheets' | 'slides'; exp?: number },
    now?: number,
  ): string;
  export function verifyToken(secret: string, token: string, now?: number): { doc: string; sub: string; name: string; role: string; app: string; iat: number; exp: number };
}
