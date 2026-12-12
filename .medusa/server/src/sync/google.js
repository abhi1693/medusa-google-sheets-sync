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
    async writeStatuses(reports, afterSort = false) {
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
        const serial = this.options.serialColumn;
        const serialIndex = serial ? (0, columns_1.columnIndex)(serial.letter) : undefined;
        if (serial &&
            serialIndex !== undefined &&
            (!serial.header.trim() ||
                header[serialIndex]?.userEnteredValue?.stringValue !== serial.header ||
                this.indexes.includes(serialIndex) ||
                serialIndex === outputIndex))
            throw new WorkbookUnavailable("The mapped serial number column changed. Refresh the columns and select it again.");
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
        let sorting = false;
        if (!afterSort && this.options.sortBySku) {
            const dimensionIndex = this.indexes[0];
            const keys = rows
                .slice(1)
                .map((row) => row.values?.[dimensionIndex]?.userEnteredValue?.stringValue || "");
            const order = new Intl.Collator("en", { sensitivity: "base" });
            if (keys.some((key, i) => i > 0 &&
                key &&
                (!keys[i - 1] || order.compare(keys[i - 1], key) > 0))) {
                sorting = true;
                requests.push({
                    sortRange: {
                        range: { sheetId, startRowIndex: 1, endRowIndex: rows.length },
                        sortSpecs: [{ dimensionIndex, sortOrder: "ASCENDING" }],
                    },
                });
            }
        }
        if (serialIndex !== undefined && !sorting) {
            let count = 0;
            for (let rowIndex = 1; rowIndex < rows.length; rowIndex++) {
                const values = rows[rowIndex].values;
                const sku = values?.[this.indexes[0]]?.userEnteredValue;
                const next = sku?.stringValue?.trim() || sku?.numberValue !== undefined
                    ? ++count
                    : null;
                const current = values?.[serialIndex]?.userEnteredValue;
                if (next === null ? !current : current?.numberValue === next)
                    continue;
                requests.push({
                    updateCells: {
                        start: { sheetId, rowIndex, columnIndex: serialIndex },
                        rows: [sheetRow([next])],
                        fields: "userEnteredValue",
                    },
                });
            }
        }
        if (requests.length)
            await this.post("batchUpdate", { requests });
        // Google determines the final ordering, including blanks and ties.
        if (sorting && serialIndex !== undefined)
            await this.writeStatuses(reports, true);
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ29vZ2xlLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZ29vZ2xlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUFBLDZDQUEyRDtBQUMzRCxpQ0FBcUM7QUFDckMsbUNBQTBFO0FBQzFFLHVDQUFxRTtBQUNyRSw2Q0FBbUQ7QUFDbkQsNkRBQWdEO0FBQ2hELGlDQUE2QztBQVc3QyxNQUFhLG1CQUFvQixTQUFRLEtBQUs7Q0FBRztBQUFqRCxrREFBaUQ7QUFFakQsU0FBUyxRQUFRLENBQUMsR0FBK0I7SUFDL0MsT0FBTztRQUNMLE1BQU0sRUFBRSxHQUFHLENBQUMsR0FBRyxDQUFDLENBQUMsQ0FBQyxFQUFFLEVBQUUsQ0FBQyxDQUFDO1lBQ3RCLGdCQUFnQixFQUNkLE9BQU8sQ0FBQyxLQUFLLFFBQVE7Z0JBQ25CLENBQUMsQ0FBQyxFQUFFLFdBQVcsRUFBRSxDQUFDLEVBQUU7Z0JBQ3BCLENBQUMsQ0FBQyxDQUFDLEtBQUssSUFBSTtvQkFDVixDQUFDLENBQUMsU0FBUztvQkFDWCxDQUFDLENBQUMsRUFBRSxXQUFXLEVBQUUsQ0FBQyxFQUFFO1NBQzNCLENBQUMsQ0FBQztLQUNKLENBQUE7QUFDSCxDQUFDO0FBQ0QsTUFBYSxRQUFRO0lBSVQ7SUFIRixPQUFPLENBQVU7SUFDakIsSUFBSSxDQUE2QztJQUN6RCxZQUNVLE9BU1AsRUFDRCxXQUE2QjtRQVZyQixZQUFPLEdBQVAsT0FBTyxDQVNkO1FBR0QsSUFBSSxDQUFDLE9BQU8sR0FBRyxDQUFDLE9BQU8sQ0FBQyxPQUFPLElBQUksd0JBQWMsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxxQkFBVyxDQUFDLENBQUE7UUFDbkUsSUFBSSxjQUFjLElBQUksV0FBVyxFQUFFLENBQUM7WUFDbEMsSUFBSSxDQUFDLElBQUksR0FBRyxJQUFBLG1CQUFXLEdBQUUsQ0FBQTtZQUN6QixJQUFJLENBQUMsSUFBSSxDQUFDLGNBQWMsQ0FBQyxFQUFFLGFBQWEsRUFBRSxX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