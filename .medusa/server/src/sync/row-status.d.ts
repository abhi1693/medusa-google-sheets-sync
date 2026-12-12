import type { CatalogRow, Issue } from "./types";
export declare const statusHeader = "Sync status";
export type RowReport = {
    values: unknown[];
    message: string;
};
export declare function rowReports(grid: unknown[][], catalog: Map<string, CatalogRow>, issues: Issue[]): RowReport[];
