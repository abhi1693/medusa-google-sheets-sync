import type { SheetColumns, WorksheetColumn } from "./columns";
import type { AuthenticatedMedusaRequest } from "@medusajs/framework/http";
export interface SyncOptions {
    lockProvider?: string;
    authorize: (req: AuthenticatedMedusaRequest, action: "view" | "push" | "pull" | "settings.view" | "settings.manage") => Promise<boolean>;
}
export interface SyncSettings {
    serialColumn?: WorksheetColumn | null;
    statusColumn?: WorksheetColumn | null;
    columnHeaders?: SheetColumns;
    columns?: SheetColumns;
    spreadsheetId: string;
    sheetId: number;
    locationId: string;
    currencyDigits?: number;
    currencyCode: string;
    removeBlankRows?: boolean;
    colorSyncStatus?: boolean;
    sortBySku?: boolean;
    twoWay: boolean;
    automatic: boolean;
    webhookSecret: string;
}
export type ResolvedOptions = SyncSettings & {
    headers: [string, string, string];
};
export type Field = "price" | "qty";
export interface SyncRow {
    sku: string;
    published?: boolean;
    variantId: string;
    priceSetId: string;
    priceId: string;
    stockVersion?: string;
    price: number | null;
    qty: number | null;
}
export interface CatalogRow extends SyncRow {
    itemId: string;
    levelId: string;
    stockProblem?: string;
}
export type SheetRow = {
    sku: string;
    price: unknown;
    qty: unknown;
};
export type Issue = {
    retryableWrite?: boolean;
    retryAt?: number;
    attempts?: number;
    observedSince?: string | null;
    creatingPrice?: boolean;
    sku: string;
    field?: Field;
    message: string;
    value?: number;
};
export type Intent = {
    sku: string;
    field: Field;
    value: number;
    attempts?: number;
    observedSince?: string | null;
    creatingPrice?: boolean;
};
export type Receipt = Intent & {
    priceId?: string;
    stockVersion?: string;
    issue?: Issue;
    applied?: boolean;
    time?: string;
    before?: number | null;
};
export type CellPatch = {
    native: SyncRow;
    field: Field;
    rowIndex: number;
    before: number | null;
    after: number;
};
export type Backup = {
    backupId: number;
    backupTitle: string;
};
export type SheetPlan = Backup & {
    patches: CellPatch[];
    appendAt?: number;
    gridRows?: number;
    additions: SyncRow[];
};
export type ExportPlan = Backup & {
    preserveBackup?: boolean;
    before: string;
    catalog: SyncRow[];
};
export type SyncState = {
    baseline: SyncRow[] | null;
    exportPlan: ExportPlan | null;
    sheetPlan?: SheetPlan | null;
    headers?: [string, string, string];
    displacedCells?: {
        sku: string;
        field: Field;
        value: number;
        backupTitle: string;
    }[];
    intent: Intent | null;
    issues: Issue[];
    lastRead: string | null;
    lastPush: string | null;
    lastError: string | null;
    recent: {
        sku: string;
        field: Field;
        before: number | null;
        after: number;
        time: string;
    }[];
    backup: string | null;
};
export declare function initialState(): SyncState;
export type SyncChange = {
    sku: string;
    field: Field;
    value: number;
    target: "store" | "sheet";
} | {
    sku: string;
    target: "append";
};
export type SyncResult = {
    applied: number;
    failed: {
        sku: string;
        field: Field;
        message: string;
    }[];
};
export type SyncSteps = {
    prices: () => Promise<SyncResult>;
    quantities: () => Promise<SyncResult>;
    saveChanges: () => Promise<{
        patched: number;
        added: number;
    }>;
    report: () => Promise<{
        issues: number;
    }>;
};
