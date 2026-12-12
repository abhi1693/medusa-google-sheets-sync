import { type RowReport } from "./row-status";
import type { Workbook } from "./google";
import type { SyncChange, SyncResult, CatalogRow, Field, Receipt, ResolvedOptions, SyncState } from "./types";
export interface Operations {
    workbook: Pick<Workbook, "read" | "hasBackup" | "export" | "writeChanges" | "removeBackup" | "cancelBatch">;
    batch?(changes: SyncChange[], execute: () => Promise<SyncResult>): Promise<void>;
    report?(rows: RowReport[]): Promise<void>;
    catalog(): Promise<CatalogRow[]>;
    apply(before: CatalogRow, current: CatalogRow, field: Field, value: number, since: string | null): Promise<string | void>;
    checkpoint(edit: Receipt): Promise<void>;
    save(state: SyncState): Promise<void>;
}
export declare function finishExport(state: SyncState, ops: Operations): Promise<void>;
export declare function abandonExport(state: SyncState, ops: Operations, expected: string): Promise<void>;
export declare function push(state: SyncState, config: ResolvedOptions, ops: Operations): Promise<void>;
export declare function pull(state: SyncState, config: ResolvedOptions, ops: Operations): Promise<void>;
