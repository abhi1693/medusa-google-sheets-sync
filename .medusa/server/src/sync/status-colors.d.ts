type ExistingRule = {
    booleanRule?: {
        condition?: {
            values?: {
                userEnteredValue?: string;
            }[];
        };
    };
    ranges?: {
        startColumnIndex?: number;
        endColumnIndex?: number;
        startRowIndex?: number;
    }[];
};
export declare function statusColorRequests(sheetId: number, indexes: number[], status: number, enabled: boolean, existing?: ExistingRule[]): unknown[];
export {};
