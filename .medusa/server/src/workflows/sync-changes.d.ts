import type { MedusaContainer } from "@medusajs/framework/types";
import type { SyncChange, SyncResult } from "../sync/types";
export declare const syncChangesWorkflow: import("@medusajs/framework/workflows-sdk").ReturnWorkflow<{
    changes: SyncChange[];
}, SyncResult, []>;
export declare function runChanges(scope: MedusaContainer, changes: SyncChange[], execute: () => Promise<SyncResult>): Promise<void>;
