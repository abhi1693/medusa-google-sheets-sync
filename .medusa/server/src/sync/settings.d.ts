import { type GoogleCredential } from "./oauth";
import { type SheetColumns, type WorksheetColumn } from "./columns";
import type { MedusaContainer } from "@medusajs/framework/types";
import type SheetSyncService from "../modules/google-sheets-sync/service";
import type { SyncSettings } from "./types";
export declare const moduleFor: (scope: MedusaContainer) => SheetSyncService;
export declare class SettingsError extends Error {
    readonly status: number;
    constructor(message: string, status?: number);
}
type Credentials = {
    client_email: string;
    private_key: string;
};
interface Stored {
    serialColumn?: WorksheetColumn | null;
    statusColumn?: WorksheetColumn | null;
    pendingConsent?: string | null;
    columnHeaders?: SheetColumns | null;
    columns?: SheetColumns;
    spreadsheetId?: string;
    sheetId?: number;
    locationId?: string;
    currencyCode?: string;
    removeBlankRows?: boolean;
    colorSyncStatus?: boolean;
    sortBySku?: boolean;
    twoWay?: boolean;
    automatic?: boolean;
    credential?: string | null;
    webhook?: string;
    verifiedAt?: string | null;
    tabName?: string;
    generation?: string;
}
export declare function parseAccount(value: unknown): Credentials;
export declare function bindingId(config: Pick<SyncSettings, "spreadsheetId" | "sheetId" | "currencyCode" | "locationId">, generation?: string): string;
export declare function runtime(scope: MedusaContainer): Promise<{
    config: SyncSettings;
    service: SheetSyncService;
    saved: Stored;
    credentials: GoogleCredential | undefined;
    revision: number;
    id: string;
}>;
export declare function locked<T>(scope: MedusaContainer, work: () => Promise<T>): Promise<T>;
export declare function listWorksheetColumns(scope: MedusaContainer): Promise<{
    columns: {
        letter: string;
        header: string;
    }[];
    statusColumns: {
        letter: string;
        header: string;
    }[];
    revision: number;
}>;
export declare function readSettings(scope: MedusaContainer): Promise<{
    revision: number;
    serialColumn: WorksheetColumn | null | undefined;
    statusColumn: WorksheetColumn | null | undefined;
    columns: SheetColumns | undefined;
    spreadsheetId: string;
    sheetId: number;
    locationId: string;
    currencyCode: string;
    removeBlankRows: boolean | undefined;
    colorSyncStatus: boolean | undefined;
    sortBySku: boolean | undefined;
    twoWay: boolean;
    automatic: boolean;
    serviceAccountEmail: string | null;
    googleAccountConnected: boolean;
    oauthEnabled: boolean;
    webhookConfigured: boolean;
    verifiedAt: string | null;
    tabName: string | null;
    locations: {
        id: string;
        name: string;
    }[];
    headers: SheetColumns | null;
}>;
export declare function changeSettings(scope: MedusaContainer, body: unknown, verifyOnly?: boolean, actor?: string): Promise<{
    url: string;
} | {
    verified: boolean;
    tabName: string | null | undefined;
    verifiedAt: string | null | undefined;
    saved?: undefined;
    revision?: undefined;
} | {
    verified?: undefined;
    tabName?: undefined;
    verifiedAt?: undefined;
    saved: boolean;
    revision: number;
}>;
export {};
