"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.Workbook = exports.WorkbookUnavailable = void 0;
const status_colors_1 = require("./status-colors");
const row_status_1 = require("./row-status");
const grid_1 = require("./grid");
const oauth_1 = require("./oauth");
const columns_1 = require("./columns");
const node_crypto_1 = require("node:crypto");
const google_auth_library_1 = require("google-auth-library");
const grid_2 = require("./grid");
function emptyRow(row, serialIndex) {
    return !(row.values || []).some((cell, index) => {
        if (cell?.note)
            return true;
        const value = cell?.userEnteredValue;
        if (!value)
            return !!cell?.effectiveValue;
        if (value.stringValue === "")
            return false;
        if (index === serialIndex &&
            (value.numberValue !== undefined || /^\d+$/.test(value.stringValue ?? "")))
            return false;
        return true;
    });
}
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
        else {
            this.auth = new google_auth_library_1.GoogleAuth({
                authClient: new google_auth_library_1.JWT({
                    email: credentials.client_email,
                    key: credentials.private_key,
                    scopes: oauth_1.googleScopes,
                }),
            });
        }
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
    async outputTab(sheetId) {
        const { sheets } = await this.post("getByDataFilter?fields=sheets(properties(sheetId,title,gridProperties),conditionalFormats,data(rowData(values(userEnteredValue,note,effectiveValue,effectiveFormat(numberFormat(type))))))", { dataFilters: [{ gridRange: { sheetId } }] });
        const tab = sheets.find((tab) => tab.properties.sheetId === sheetId);
        if (!tab)
            throw new WorkbookUnavailable("The connected worksheet could not be found.");
        return tab;
    }
    async removeEmptyRows(rows, serialIndex) {
        // Ignore unused rows at the bottom of the grid. Process contiguous gaps
        // from the bottom so a deletion cannot shift the next target.
        let end = rows.length;
        while (end > 1 && emptyRow(rows[end - 1]))
            end--;
        const ranges = [];
        for (let i = end - 1; i >= 1; i--) {
            if (!emptyRow(rows[i], serialIndex))
                continue;
            const last = ranges.at(-1);
            if (last?.startIndex === i + 1)
                last.startIndex = i;
            else
                ranges.push({
                    sheetId: this.options.sheetId,
                    dimension: "ROWS",
                    startIndex: i,
                    endIndex: i + 1,
                });
        }
        if (!ranges.length)
            return false;
        const backup = {
            backupId: (0, node_crypto_1.randomInt)(1, 2147483647),
            backupTitle: "Row cleanup backup " + (0, node_crypto_1.randomUUID)(),
        };
        await this.post("batchUpdate", {
            requests: [
                this.copyTab(backup),
                ...ranges.map((range) => ({ deleteDimension: { range } })),
            ],
        });
        // The duplicate is the actual sheet immediately before deletion. Keep
        // it if an editor filled a gap between our read and the atomic batch.
        const snapshot = await this.outputTab(backup.backupId);
        const original = snapshot.data?.[0]?.rowData ?? [];
        if (snapshot.properties.title !== backup.backupTitle ||
            ranges.some((r) => original
                .slice(r.startIndex, r.endIndex)
                .some((row) => !emptyRow(row, serialIndex))))
            throw new WorkbookUnavailable("A row changed during cleanup. Review the preserved tab " +
                backup.backupTitle +
                ".");
        await this.removeBackup(backup.backupId);
        return true;
    }
    async writeStatuses(reports, afterSort = false, cleaned = false) {
        const sheetId = this.options.sheetId;
        const tab = await this.outputTab(sheetId);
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
        if (!cleaned &&
            !afterSort &&
            this.options.removeBlankRows &&
            (await this.removeEmptyRows(rows, serialIndex)))
            return this.writeStatuses(reports, false, true);
        const requests = [];
        if (outputIndex >= tab.properties.gridProperties.columnCount)
            requests.push({
                appendDimension: {
                    sheetId,
                    dimension: "COLUMNS",
                    length: outputIndex + 1 - tab.properties.gridProperties.columnCount,
                },
            });
        requests.push(...(0, status_colors_1.statusColorRequests)(sheetId, this.indexes, outputIndex, !!this.options.colorSyncStatus, tab.conditionalFormats));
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ29vZ2xlLmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9nb29nbGUudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBQUEsbURBQXFEO0FBQ3JELDZDQUEyRDtBQUMzRCxpQ0FBcUM7QUFDckMsbUNBQTBFO0FBQzFFLHVDQUFxRTtBQUNyRSw2Q0FBbUQ7QUFDbkQsNkRBQXFEO0FBQ3JELGlDQUE2QztBQU03QyxTQUFTLFFBQVEsQ0FBQyxHQUFjLEVBQUUsV0FBb0I7SUFDcEQsT0FBTyxDQUFDLENBQUMsR0FBRyxDQUFDLE1BQU0sSUFBSSxFQUFFLENBQUMsQ0FBQyxJQUFJLENBQUMsQ0FBQyxJQUFJLEVBQUUsS0FBSyxFQUFFLEVBQUU7UUFDOUMsSUFBSSxJQUFJLEVBQUUsSUFBSTtZQUFFLE9BQU8sSUFBSSxDQUFBO1FBQzNCLE1BQU0sS0FBSyxHQUFHLElBQUksRUFBRSxnQkFBZ0IsQ0FBQTtRQUNwQyxJQUFJLENBQUMsS0FBSztZQUFFLE9BQU8sQ0FBQyxDQUFDLElBQUksRUFBRSxjQUFjLENBQUE7UUFDekMsSUFBSSxLQUFLLENBQUMsV0FBVyxLQUFLLEVBQUU7WUFBRSxPQUFPLEtBQUssQ0FBQTtRQUMxQyxJQUNFLEtBQUssS0FBSyxXQUFXO1lBQ3JCLENBQUMsS0FBSyxDQUFDLFdBQVcsS0FBSyxTQUFTLElBQUksT0FBTyxDQUFDLElBQUksQ0FBQyxLQUFLLENBQUMsV0FBVyxJQUFJLEVBQUUsQ0FBQyxDQUFDO1lBRTFFLE9BQU8sS0FBSyxDQUFBO1FBQ2QsT0FBTyxJQUFJLENBQUE7SUFDYixDQUFDLENBQUMsQ0FBQTtBQUNKLENBQUM7QUFVRCx5QkFBaUMsU0FBUSxLQUFLO0NBQUc7O0FBRWpELFNBQVMsUUFBUSxDQUFDLEdBQStCO0lBQy9DLE9BQU87UUFDTCxNQUFNLEVBQUUsR0FBRyxDQUFDLEdBQUcsQ0FBQyxDQUFDLENBQUMsRUFBRSxFQUFFLENBQUMsQ0FBQztZQUN0QixnQkFBZ0IsRUFDZCxPQUFPLENBQUMsS0FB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