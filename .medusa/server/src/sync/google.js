"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Workbook = exports.WorkbookUnavailable = void 0;
const row_status_1 = require("./row-status");
const grid_1 = require("./grid");
const oauth_1 = require("./oauth");
const columns_1 = require("./columns");
const node_crypto_1 = require("node:crypto");
const google_auth_library_1 = require("google-auth-library");
const grid_2 = require("./grid");
class WorkbookUnavailable extends Error {
}
exports.WorkbookUnavailable = WorkbookUnavailable;
function sheetRow(row) {
    return {
        values: row.map((v) => ({
            userEnteredValue: typeof v === "string"
                ? { stringValue: v }
                : v === null
                    ? undefined
                    : { numberValue: v },
        })),
    };
}
class Workbook {
    options;
    indexes;
    auth;
    constructor(options, credentials) {
        this.options = options;
        this.indexes = (options.columns ?? columns_1.defaultColumns).map(columns_1.columnIndex);
        if ("refreshToken" in credentials) {
            this.auth = (0, oauth_1.oauthClient)();
            this.auth.setCredentials({ refresh_token: credentials.refreshToken });
        }
        else
            this.auth = new google_auth_library_1.GoogleAuth({ credentials, scopes: oauth_1.googleScopes });
    }
    async checkActive() {
        const { data } = await this.auth
            .request({
            url: "https://www.googleapis.com/drive/v3/files/" +
                encodeURIComponent(this.options.spreadsheetId),
            params: { fields: "trashed", supportsAllDrives: true },
            timeout: 15000,
            retry: false,
        })
            .catch((error) => {
            const status = error?.response?.status;
            const oauth = error?.response?.data;
            if (oauth?.error === "invalid_grant" || status === 401) {
                if (!(this.auth instanceof google_auth_library_1.GoogleAuth))
                    throw new WorkbookUnavailable("Google authorization expired or was revoked. Sign in again in Connection.");
                const missing = oauth?.error_description === "Invalid grant: account not found";
                throw new WorkbookUnavailable(missing
                    ? "Google could not find the configured service account. Update its credentials in Connection."
                    : "Google rejected the service account credentials. Check that the account and key are active.");
            }
            if (status === 404)
                throw new WorkbookUnavailable("Google Drive could not find the workbook. Check its ID and sharing settings.");
            if (status === 403)
                throw new WorkbookUnavailable("Google Drive denied access to the workbook metadata. Check the Drive API is enabled and the workbook is shared with the service account.");
            throw error;
        });
        if (data.trashed === true)
            throw new WorkbookUnavailable("This workbook is in Google Drive trash. Restore it or connect a different workbook.");
        if (data.trashed !== false)
            throw new WorkbookUnavailable("Google Drive could not confirm that this workbook is active. Try again.");
    }
    async verifyAccess() {
        await this.checkActive();
        const { sheets } = (await this.auth.request({
            url: "https://sheets.googleapis.com/v4/spreadsheets/" +
                encodeURIComponent(this.options.spreadsheetId),
            params: { fields: "sheets(properties(sheetId,title))" },
            timeout: 15000,
            retry: false,
        })).data;
        const tab = sheets.find((s) => s.properties.sheetId === this.options.sheetId);
        if (!tab)
            throw new WorkbookUnavailable("The selected tab could not be found in this workbook. Check the tab ID (gid).");
        const marker = "sheets-sync-access-" + (0, node_crypto_1.randomUUID)();
        await this.post("batchUpdate", {
            requests: [
                {
                    findReplace: {
                        find: marker,
                        replacement: marker,
                        matchEntireCell: true,
                        range: {
                            sheetId: this.options.sheetId,
                            startColumnIndex: 0,
                            endColumnIndex: 1,
                            startRowIndex: 0,
                            endRowIndex: 1,
                        },
                    },
                },
            ],
        });
        return tab.properties.title;
    }
    async post(method, body) {
        const id = encodeURIComponent(this.options.spreadsheetId);
        const response = await this.auth.request({
            url: "https://sheets.googleapis.com/v4/spreadsheets/" + id + ":" + method,
            method: "POST",
            data: body,
            timeout: 20000,
            retry: false,
        });
        return response.data;
    }
    async listColumns() {
        const { sheetId } = this.options;
        const { sheets } = await this.post("getByDataFilter?fields=sheets(properties(sheetId,gridProperties(columnCount)),data(rowData(values(userEnteredValue))))", {
            dataFilters: [
                { gridRange: { sheetId, startRowIndex: 0, endRowIndex: 1 } },
            ],
        });
        const tab = sheets.find((s) => s.properties.sheetId === sheetId);
        if (!tab)
            throw new WorkbookUnavailable("The connected worksheet could not be found.");
        const cells = tab.data?.[0]?.rowData?.[0]?.values ?? [];
        const hasHeaders = cells.some((cell) => cell?.userEnteredValue &&
            cell.userEnteredValue.stringValue !== row_status_1.statusHeader);
        const statusColumns = Array.from({ length: tab.properties.gridProperties.columnCount }, (_, index) => ({
            letter: (0, columns_1.columnLetter)(index),
            header: cells[index]?.userEnteredValue?.stringValue ?? "",
        }));
        const columns = statusColumns.filter((column) => column.header !== row_status_1.statusHeader && (!hasHeaders || column.header.trim()));
        return { columns, statusColumns };
    }
    async read(sheetId = this.options.sheetId) {
        const result = await this.post("getByDataFilter?fields=sheets(properties(sheetId,title,gridProperties),data(rowData(values(userEnteredValue,effectiveFormat(numberFormat(type))))))", {
            dataFilters: [
                {
                    gridRange: {
                        sheetId,
                        startColumnIndex: 0,
                        endColumnIndex: Math.max(...this.indexes) + 1,
                    },
                },
            ],
            includeGridData: true,
        });
        const tab = result.sheets.find((tab) => tab.properties.sheetId === sheetId);
        if (!tab)
            throw Error("The configured Google Sheets tab could not be read.");
        const grid = (tab.data?.[0]?.rowData || []).map((row) => this.indexes.map((i) => (0, grid_2.cellValue)(row.values?.[i])));
        while (grid.length && grid[grid.length - 1].every((v) => v === null))
            grid.pop();
        return {
            grid,
            rows: tab.properties.gridProperties.rowCount,
            title: tab.properties.title,
        };
    }
    async writeStatuses(reports) {
        const sheetId = this.options.sheetId;
        const { sheets } = await this.post("getByDataFilter?fields=sheets(properties(sheetId,gridProperties),data(rowData(values(userEnteredValue,effectiveFormat(numberFormat(type))))))", { dataFilters: [{ gridRange: { sheetId } }] });
        const tab = sheets.find((tab) => tab.properties.sheetId === sheetId);
        if (!tab)
            throw new WorkbookUnavailable("The connected worksheet could not be found.");
        const rows = tab.data?.[0]?.rowData || [];
        const header = rows[0]?.values || [];
        (0, grid_1.checkHeaders)(this.indexes.map((i) => (0, grid_2.cellValue)(header[i])), this.options.headers, this.options.columns);
        const matches = header.flatMap((cell, i) => cell?.userEnteredValue?.stringValue === row_status_1.statusHeader ? [i] : []);
        const selected = this.options.statusColumn;
        const selectedIndex = selected ? (0, columns_1.columnIndex)(selected.letter) : undefined;
        if (selected && selectedIndex !== undefined) {
            const cell = header[selectedIndex]?.userEnteredValue;
            const empty = !cell &&
                !selected.header &&
                rows.every((row) => !row.values?.[selectedIndex]?.userEnteredValue);
            if (selectedIndex >= tab.properties.gridProperties.columnCount ||
                this.indexes.includes(selectedIndex) ||
                (!empty && cell?.stringValue !== (selected.header || row_status_1.statusHeader)))
                throw new WorkbookUnavailable("The mapped Sync status column changed. Refresh the columns in Sync settings and select it again.");
        }
        if (!selected && (matches.length > 1 || this.indexes.includes(matches[0])))
            throw new WorkbookUnavailable("Use one separate Sync status column, outside the SKU, price and quantity mapping.");
        // Append after all occupied cells, including merchant columns without a header.
        const outputIndex = selectedIndex ??
            matches[0] ??
            rows.reduce((last, row) => (row.values || []).reduce((n, cell, i) => (cell?.userEnteredValue ? Math.max(n, i + 1) : n), last), Math.max(...this.indexes) + 1);
        const requests = [];
        if (outputIndex >= tab.properties.gridProperties.columnCount)
            requests.push({
                appendDimension: {
                    sheetId,
                    dimension: "COLUMNS",
                    length: outputIndex + 1 - tab.properties.gridProperties.columnCount,
                },
            });
        const known = new Map(reports.map((report) => [JSON.stringify(report.values), report.message]));
        for (const [rowIndex, row] of rows.entries()) {
            const values = this.indexes.map((i) => (0, grid_2.cellValue)(row.values?.[i]));
            const message = rowIndex === 0
                ? selected?.header || row_status_1.statusHeader
                : values.every((v) => v === null || v === "")
                    ? ""
                    : (known.get(JSON.stringify(values)) ?? "Pending sync");
            const current = row.values?.[outputIndex]?.userEnteredValue;
            if (current?.stringValue === message || (!current && !message))
                continue;
            requests.push({
                updateCells: {
                    start: { sheetId, rowIndex, columnIndex: outputIndex },
                    rows: [sheetRow([message || null])],
                    fields: "userEnteredValue",
                },
            });
        }
        // Sort last so every status uses the row positions just read. Omitting
        // column bounds keeps all merchant cells attached to the same SKU.
        if (this.options.sortBySku) {
            const dimensionIndex = this.indexes[0];
            const keys = rows
                .slice(1)
                .map((row) => row.values?.[dimensionIndex]?.userEnteredValue?.stringValue || "");
            const order = new Intl.Collator("en", { sensitivity: "base" });
            if (keys.some((key, i) => i > 0 &&
                key &&
                (!keys[i - 1] || order.compare(keys[i - 1], key) > 0))) {
                requests.push({
                    sortRange: {
                        range: { sheetId, startRowIndex: 1, endRowIndex: rows.length },
                        sortSpecs: [{ dimensionIndex, sortOrder: "ASCENDING" }],
                    },
                });
            }
        }
        if (requests.length)
            await this.post("batchUpdate", { requests });
    }
    async hasBackup(id) {
        const response = await this.auth.request({
            url: "https://sheets.googleapis.com/v4/spreadsheets/" +
                encodeURIComponent(this.options.spreadsheetId),
            params: { fields: "sheets(properties(sheetId))" },
            timeout: 20000,
        });
        return response.data.sheets.some((tab) => tab.properties.sheetId === id);
    }
    async cancelBatch(plan) {
        // Compete for the same unique sheet ID as the original atomic batch.
        // A delayed request can never overwrite edits after cancellation succeeds.
        const title = "Cancelled " + plan.backupTitle;
        try {
            await this.post("batchUpdate", {
                requests: [
                    {
                        addSheet: {
                            properties: {
                                sheetId: plan.backupId,
                                title,
                                hidden: true,
                                gridProperties: {
                                    rowCount: 1,
                                    columnCount: Math.max(...this.indexes) + 1,
                                },
                            },
                        },
                    },
                ],
            });
            return true;
        }
        catch (error) {
            if (!(await this.hasBackup(plan.backupId)))
                throw error;
            const actual = (await this.read(plan.backupId)).title;
            if (actual === title)
                return true;
            if (actual === plan.backupTitle)
                return false;
            throw new Error("The pending batch ID belongs to a different tab.");
        }
    }
    async export(plan, gridRows, grid) {
        const sheetId = this.options.sheetId;
        const remaining = new Map(plan.catalog.map((row) => [row.sku, row]));
        const rows = [this.options.headers];
        // Keep the merchant's other cells on the same row as their SKU.
        for (const [sku] of grid.slice(1)) {
            const row = typeof sku === "string" ? remaining.get(sku) : undefined;
            rows.push(row ? [row.sku, row.price, row.qty] : [null, null, null]);
            if (row)
                remaining.delete(row.sku);
        }
        const requests = [this.copyTab(plan)];
        const appendAt = rows.length;
        for (const row of remaining.values())
            rows.push([row.sku, row.price, row.qty]);
        if (rows.length > gridRows)
            requests.push({
                appendDimension: {
                    sheetId,
                    dimension: "ROWS",
                    length: rows.length - gridRows,
                },
            });
        if (grid.length && remaining.size)
            requests.push({
                insertDimension: {
                    range: {
                        sheetId,
                        dimension: "ROWS",
                        startIndex: appendAt,
                        endIndex: rows.length,
                    },
                    inheritFromBefore: true,
                },
            });
        for (const [field, columnIndex] of this.indexes.entries())
            requests.push({
                updateCells: {
                    start: { sheetId, rowIndex: 0, columnIndex },
                    rows: rows.map((row) => sheetRow([row[field]])),
                    fields: "userEnteredValue",
                },
            });
        await this.post("batchUpdate", { requests });
    }
    copyTab(plan) {
        return {
            duplicateSheet: {
                sourceSheetId: this.options.sheetId,
                newSheetId: plan.backupId,
                newSheetName: plan.backupTitle,
            },
        };
    }
    async writeChanges(plan) {
        const requests = plan.patches.map(({ rowIndex, field, after }) => ({
            updateCells: {
                start: {
                    sheetId: this.options.sheetId,
                    rowIndex,
                    columnIndex: this.indexes[field === "price" ? 1 : 2],
                },
                rows: [{ values: [{ userEnteredValue: { numberValue: after } }] }],
                fields: "userEnteredValue",
            },
        }));
        if (plan.additions.length) {
            const previous = plan.gridRows === undefined || plan.appendAt === undefined
                ? await this.read()
                : null;
            requests.push(...this.publicationRequests(plan, plan.gridRows ?? previous.rows, plan.appendAt ?? previous.grid.length));
        }
        await this.post("batchUpdate", {
            requests: [this.copyTab(plan), ...requests],
        });
    }
    publicationRequests(plan, gridRows, appendAt) {
        // Compute the anti-join against the actual pre-write snapshot inside the
        // same atomic batch. A collaborator can enter a new SKU after our read.
        // Only the scratch sheet is sorted or deduplicated.
        const sheetId = this.options.sheetId, scratch = (0, node_crypto_1.randomInt)(1, 2147483647);
        const n = plan.additions.length;
        const keyColumn = {
            sheetId: scratch,
            startColumnIndex: 0,
            endColumnIndex: 1,
        };
        const prefix = (0, node_crypto_1.randomUUID)() + "-";
        return [
            {
                addSheet: {
                    properties: {
                        sheetId: scratch,
                        hidden: true,
                        gridProperties: {
                            columnCount: 5,
                            rowCount: Math.max(gridRows + n, n + 1),
                        },
                    },
                },
            },
            {
                copyPaste: {
                    source: {
                        sheetId: plan.backupId,
                        startRowIndex: 0,
                        startColumnIndex: this.indexes[0],
                        endColumnIndex: this.indexes[0] + 1,
                    },
                    destination: { ...keyColumn, startRowIndex: 0, endRowIndex: 1 },
                    pasteType: "PASTE_VALUES",
                },
            },
            {
                updateCells: {
                    range: {
                        sheetId: scratch,
                        startRowIndex: 0,
                        endRowIndex: 1,
                        startColumnIndex: 0,
                        endColumnIndex: 1,
                    },
                    fields: "userEnteredValue",
                },
            },
            ...plan.additions.map((r, i) => ({
                findReplace: {
                    range: keyColumn,
                    find: r.sku,
                    replacement: prefix + i,
                    matchEntireCell: true,
                    matchCase: true,
                    searchByRegex: false,
                },
            })),
            {
                appendCells: {
                    sheetId: scratch,
                    rows: plan.additions.map((r, i) => sheetRow([prefix + i, 1, r.sku, r.price, r.qty])),
                    fields: "userEnteredValue",
                },
            },
            {
                deleteDuplicates: {
                    range: { sheetId: scratch },
                    comparisonColumns: [
                        {
                            sheetId: scratch,
                            dimension: "COLUMNS",
                            startIndex: 0,
                            endIndex: 1,
                        },
                    ],
                },
            },
            {
                sortRange: {
                    range: { sheetId: scratch },
                    sortSpecs: [{ dimensionIndex: 1, sortOrder: "DESCENDING" }],
                },
            },
            // Insert whole rows so a concurrent human row or columns outside A:C
            // keep their contents. Suppressed candidates yield empty managed cells.
            ...(appendAt + n > gridRows
                ? [{ appendDimension: { sheetId, dimension: "ROWS", length: n } }]
                : []),
            {
                insertDimension: {
                    range: {
                        sheetId,
                        dimension: "ROWS",
                        startIndex: appendAt,
                        endIndex: appendAt + n,
                    },
                    inheritFromBefore: true,
                },
            },
            ...this.indexes.map((column, i) => ({
                copyPaste: {
                    source: {
                        sheetId: scratch,
                        startRowIndex: 0,
                        endRowIndex: n,
                        startColumnIndex: 2 + i,
                        endColumnIndex: 3 + i,
                    },
                    destination: {
                        sheetId,
                        startRowIndex: appendAt,
                        endRowIndex: appendAt + n,
                        startColumnIndex: column,
                        endColumnIndex: column + 1,
                    },
                    pasteType: "PASTE_VALUES",
                },
            })),
            { deleteSheet: { sheetId: scratch } },
        ];
    }
    async removeBackup(sheetId) {
        await this.post("batchUpdate", { requests: [{ deleteSheet: { sheetId } }] });
    }
}
exports.Workbook = Workbook;
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ29vZ2xlLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZ29vZ2xlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUFBLDZDQUEyRDtBQUMzRCxpQ0FBcUM7QUFDckMsbUNBQTBFO0FBQzFFLHVDQUFxRTtBQUNyRSw2Q0FBbUQ7QUFDbkQsNkRBQWdEO0FBQ2hELGlDQUE2QztBQVc3QyxNQUFhLG1CQUFvQixTQUFRLEtBQUs7Q0FBRztBQUFqRCxrREFBaUQ7QUFFakQsU0FBUyxRQUFRLENBQUMsR0FBK0I7SUFDL0MsT0FBTztRQUNMLE1BQU0sRUFBRSxHQUFHLENBQUMsR0FBRyxDQUFDLENBQUMsQ0FBQyxFQUFFLEVBQUUsQ0FBQyxDQUFDO1lBQ3RCLGdCQUFnQixFQUNkLE9BQU8sQ0FBQyxLQUFLLFFBQVE7Z0JBQ25CLENBQUMsQ0FBQyxFQUFFLFdBQVcsRUFBRSxDQUFDLEVBQUU7Z0JBQ3BCLENBQUMsQ0FBQyxDQUFDLEtBQUssSUFBSTtvQkFDVixDQUFDLENBQUMsU0FBUztvQkFDWCxDQUFDLENBQUMsRUFBRSxXQUFXLEVBQUUsQ0FBQyxFQUFFO1NBQzNCLENBQUMsQ0FBQztLQUNKLENBQUE7QUFDSCxDQUFDO0FBQ0QsTUFBYSxRQUFRO0lBSVQ7SUFIRixPQUFPLENBQVU7SUFDakIsSUFBSSxDQUE2QztJQUN6RCxZQUNVLE9BUVAsRUFDRCxXQUE2QjtRQVRyQixZQUFPLEdBQVAsT0FBTyxDQVFkO1FBR0QsSUFBSSxDQUFDLE9BQU8sR0FBRyxDQUFDLE9BQU8sQ0FBQyxPQUFPLElBQUksd0JBQWMsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxxQkFBVyxDQUFDLENBQUE7UUFDbkUsSUFBSSxjQUFjLElBQUksV0FBVyxFQUFFLENBQUM7WUFDbEMsSUFBSSxDQUFDLElBQUksR0FBRyxJQUFBLG1CQUFXLEdBQUUsQ0FBQTtZQUN6QixJQUFJLENBQUMsSUFBSSxDQUFDLGNBQWMsQ0FBQyxFQUFFLGFBQWEsRUFBRSxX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