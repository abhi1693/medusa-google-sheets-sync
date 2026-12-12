import type SheetSyncService from "../modules/google-sheets-sync/service";
import type { Receipt, SyncState } from "./types";
export declare function openJournal(service: SheetSyncService, binding: string, state: SyncState): Promise<{
    checkpoint(receipt: Receipt): Promise<void>;
    ids: Set<string>;
}>;
