import type { Field, SheetRow } from "./types";
export interface Cell {
    userEnteredValue?: {
        numberValue?: number;
        stringValue?: string;
        formulaValue?: string;
        boolValue?: boolean;
    };
    effectiveFormat?: {
        numberFormat?: {
            type?: string;
        };
    };
}
export declare function cellValue(cell?: Cell): unknown;
export declare function sheetNumber(value: unknown): unknown;
export declare class HeaderMismatch extends Error {
}
export declare function checkHeaders(row: unknown[], headers: string[], columns?: import("./columns").SheetColumns): void;
export declare function parseGrid(grid: unknown[][], headers: string[], columns?: import("./columns").SheetColumns): SheetRow[];
export declare function validNumber(field: Field, value: unknown, digits?: number): value is number;
export declare function digest(grid: unknown[][]): string;
export declare function duplicateSkus(rows: {
    sku: string;
}[]): Set<string>;
