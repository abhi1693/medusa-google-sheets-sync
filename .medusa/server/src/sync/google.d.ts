import { type RowReport } from "./row-status";
import { type GoogleCredential } from "./oauth";
import type { Backup, ExportPlan, SheetPlan, ResolvedOptions } from "./types";
export declare class WorkbookUnavailable extends Error {
}
export declare class Workbook {
    private options;
    private indexes;
    private auth;
    constructor(options: Pick<ResolvedOptions, "spreadsheetId" | "sheetId" | "headers" | "columns" | "serialColumn" | "statusColumn" | "removeBlankRows" | "colorSyncStatus" | "sortBySku">, credentials: GoogleCredential);
    checkActive(): Promise<void>;
    verifyAccess(): Promise<string>;
    private post;
    listColumns(): Promise<{
        columns: {
            letter: string;
            header: string;
        }[];
        statusColumns: {
            letter: string;
            header: string;
        }[];
    }>;
    read(sheetId?: number): Promise<{
        grid: unknown[][];
        rows: number;
        title: string;
    }>;
    private outputTab;
    private removeEmptyRows;
    writeStatuses(reports: RowReport[], afterSort?: boolean, cleaned?: boolean): Promise<void>;
    hasBackup(id: number): Promise<boolean>;
    cancelBatch(plan: Backup): Promise<boolean>;
    export(plan: ExportPlan, gridRows: number, grid: unknown[][]): Promise<void>;
    private copyTab;
    writeChanges(plan: SheetPlan): Promise<void>;
    private publicationRequests;
    removeBackup(sheetId: number): Promise<void>;
}
