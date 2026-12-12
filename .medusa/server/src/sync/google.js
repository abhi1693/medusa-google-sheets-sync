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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ29vZ2xlLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZ29vZ2xlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUFBLG1EQUFxRDtBQUNyRCw2Q0FBMkQ7QUFDM0QsaUNBQXFDO0FBQ3JDLG1DQUEwRTtBQUMxRSx1Q0FBcUU7QUFDckUsNkNBQW1EO0FBQ25ELDZEQUFnRDtBQUNoRCxpQ0FBNkM7QUFNN0MsU0FBUyxRQUFRLENBQUMsR0FBYyxFQUFFLFdBQW9CO0lBQ3BELE9BQU8sQ0FBQyxDQUFDLEdBQUcsQ0FBQyxNQUFNLElBQUksRUFBRSxDQUFDLENBQUMsSUFBSSxDQUFDLENBQUMsSUFBSSxFQUFFLEtBQUssRUFBRSxFQUFFO1FBQzlDLElBQUksSUFBSSxFQUFFLElBQUk7WUFBRSxPQUFPLElBQUksQ0FBQTtRQUMzQixNQUFNLEtBQUssR0FBRyxJQUFJLEVBQUUsZ0JBQWdCLENBQUE7UUFDcEMsSUFBSSxDQUFDLEtBQUs7WUFBRSxPQUFPLENBQUMsQ0FBQyxJQUFJLEVBQUUsY0FBYyxDQUFBO1FBQ3pDLElBQUksS0FBSyxDQUFDLFdBQVcsS0FBSyxFQUFFO1lBQUUsT0FBTyxLQUFLLENBQUE7UUFDMUMsSUFDRSxLQUFLLEtBQUssV0FBVztZQUNyQixDQUFDLEtBQUssQ0FBQyxXQUFXLEtBQUssU0FBUyxJQUFJLE9BQU8sQ0FBQyxJQUFJLENBQUMsS0FBSyxDQUFDLFdBQVcsSUFBSSxFQUFFLENBQUMsQ0FBQztZQUUxRSxPQUFPLEtBQUssQ0FBQTtRQUNkLE9BQU8sSUFBSSxDQUFBO0lBQ2IsQ0FBQyxDQUFDLENBQUE7QUFDSixDQUFDO0FBVUQsTUFBYSxtQkFBb0IsU0FBUSxLQUFLO0NBQUc7QUFBakQsa0RBQWlEO0FBRWpELFNBQVMsUUFBUSxDQUFDLEdBQStCO0lBQy9DLE9BQU87UUFDTCxNQUFNLEVBQUUsR0FBRyxDQUFDLEdBQUcsQ0FBQyxDQUFDLENBQUMsRUFBRSxFQUFFLENBQUMsQ0FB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