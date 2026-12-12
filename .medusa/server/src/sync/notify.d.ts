import type { SyncSettings } from "./types";
export declare function verifyNotification(config: SyncSettings, body: unknown, signature: string | undefined, now?: number): string | null;
