export type SheetColumns = [string, string, string];
export declare const defaultColumns: SheetColumns;
export declare function parseColumns(input: unknown): SheetColumns;
export declare function columnIndex(letters: string): number;
export interface WorksheetColumn {
    letter: string;
    header: string;
}
export declare function columnLetter(index: number): string;
