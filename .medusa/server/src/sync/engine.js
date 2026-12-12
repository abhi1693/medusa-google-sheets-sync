"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.finishExport = finishExport;
exports.abandonExport = abandonExport;
exports.push = push;
exports.pull = pull;
const row_status_1 = require("./row-status");
const node_crypto_1 = require("node:crypto");
const catalog_1 = require("./catalog");
const grid_1 = require("./grid");
const fields = ["price", "qty"];
const blank = (v) => v === null || v === "";
const pendingSheetEdits = (rows, catalog) => {
    const map = new Map(catalog.map((r) => [r.sku, r]));
    return ((0, grid_1.duplicateSkus)(rows).size > 0 ||
        rows.some((r) => {
            const prior = map.get(r.sku);
            return !prior || fields.some((f) => !blank(r[f]) && r[f] !== prior[f]);
        }));
};
function newBackup() {
    return {
        backupId: (0, node_crypto_1.randomInt)(1, 2147483647),
        backupTitle: "Sync backup " + (0, node_crypto_1.randomUUID)(),
    };
}
async function removeBackup(state, ops, plan) {
    try {
        await ops.workbook.removeBackup(plan.backupId);
    }
    catch {
        state.lastError =
            "Sync completed. The temporary backup could not be removed: " +
                plan.backupTitle;
        await ops.save(state);
    }
}
function acceptNativeField(before, native, field) {
    before[field] = native[field];
    if (field === "price") {
        before.priceId = native.priceId;
        before.priceSetId = native.priceSetId;
    }
    else {
        before.stockVersion = native.stockVersion;
        before.itemId = native.itemId;
        before.levelId = native.levelId;
    }
}
async function finishChanges(state, ops, plan) {
    const copy = await ops.workbook.read(plan.backupId);
    if (copy.title === "Cancelled " + plan.backupTitle) {
        state.sheetPlan = null;
        await ops.save(state);
        return;
    }
    if (copy.title !== plan.backupTitle)
        throw new catalog_1.Conflict("The sheet update backup is missing or was renamed. Restore its name to resume sync.");
    const baselines = new Map(state.baseline?.map((row) => [row.sku, row]));
    let raced = false;
    for (const patch of plan.patches) {
        const source = copy.grid[patch.rowIndex] || [];
        if (source[0] === patch.native.sku &&
            source[patch.field === "price" ? 1 : 2] === patch.before) {
            const row = baselines.get(patch.native.sku);
            if (row)
                acceptNativeField(row, patch.native, patch.field);
        }
        else {
            // The copy is the actual preimage of this atomic batch. A sort or edit
            // may have displaced the cell. Hold the value we wrote until reviewed.
            raced = true;
            if (typeof source[0] === "string") {
                state.displacedCells ??= [];
                state.displacedCells.push({
                    sku: source[0],
                    field: patch.field,
                    value: patch.after,
                    backupTitle: plan.backupTitle,
                });
            }
        }
    }
    state.baseline.push(...plan.additions.filter((row) => !baselines.has(row.sku)));
    if (raced)
        state.backup = plan.backupTitle;
    state.sheetPlan = null;
    await ops.save(state);
    if (!raced)
        await removeBackup(state, ops, plan);
}
async function recoverChanges(state, ops, config) {
    const plan = state.sheetPlan;
    if (!plan)
        return;
    // The unique duplicateSheet ID makes an uncertain batch safe to retry.
    if (!(await ops.workbook.hasBackup(plan.backupId))) {
        if (config.twoWay === false) {
            if (await ops.workbook.cancelBatch(plan)) {
                state.sheetPlan = null;
                await ops.save(state);
                return;
            }
        }
        else
            await ops.workbook.writeChanges(plan);
    }
    await finishChanges(state, ops, plan);
}
async function finishExport(state, ops) {
    const plan = state.exportPlan;
    if (!plan)
        return;
    // The backup and the data write belong to one atomic Sheets request.
    // A timed-out request may still complete on Google. Keep the intent until
    // its outcome is known; a retry uses the same unique backup ID.
    const copy = await ops.workbook.read(plan.backupId);
    if (copy.title === "Cancelled " + plan.backupTitle) {
        state.exportPlan = null;
        state.lastError = null;
        await ops.save(state);
        return;
    }
    if (copy.title !== plan.backupTitle)
        throw new catalog_1.Conflict("The expected backup tab is missing or was renamed. Review the interrupted export.");
    const raced = plan.preserveBackup || (0, grid_1.digest)(copy.grid) !== plan.before;
    state.baseline = plan.catalog;
    state.lastPush = state.lastRead = new Date().toISOString();
    state.intent = null;
    state.issues = [];
    state.exportPlan = null;
    if (raced)
        state.backup = plan.backupTitle;
    state.lastError = null;
    await ops.save(state);
    if (!raced)
        await removeBackup(state, ops, plan);
}
async function abandonExport(state, ops, expected) {
    const plan = state.exportPlan;
    if (!plan || plan.backupTitle !== expected)
        throw new catalog_1.Conflict("The pending export changed. Refresh sync activity.");
    if (await ops.workbook.cancelBatch(plan)) {
        state.exportPlan = null;
        state.lastError = null;
        await ops.save(state);
    }
    else
        await finishExport(state, ops);
}
async function push(state, config, ops) {
    await recoverChanges(state, ops, { ...config, twoWay: true });
    if (state.exportPlan) {
        const plan = state.exportPlan;
        if (!(await ops.workbook.hasBackup(plan.backupId))) {
            const source = await ops.workbook.read();
            if ((0, grid_1.digest)(source.grid) !== plan.before)
                throw new catalog_1.Conflict("Sheet changed during the interrupted export. Inspect the pending export before retrying.");
            await ops.workbook.export(plan, source.rows, source.grid);
        }
        return finishExport(state, ops);
    }
    if (state.displacedCells?.length)
        throw new catalog_1.Conflict("Review the cells preserved in the backup tab before pushing.");
    if (state.intent)
        throw new catalog_1.Conflict("A store write is being reconciled. Wait for the next sheet read.");
    const source = await ops.workbook.read();
    const rows = (0, grid_1.parseGrid)(source.grid, config.headers, config.columns);
    const catalog = await ops.catalog();
    const variantIds = new Map(catalog.map((r) => [r.sku, r.variantId]));
    const retired = new Set(state.baseline
        ?.filter((r) => variantIds.get(r.sku) !== r.variantId)
        .map((r) => r.sku));
    const liveRows = rows.filter((r) => !retired.has(r.sku));
    if (liveRows.length &&
        (!state.baseline || pendingSheetEdits(liveRows, state.baseline)))
        throw new catalog_1.Conflict("Sheet contains unimported values. Review the edits before pushing. For the first push use an empty tab.");
    const plan = {
        ...newBackup(),
        catalog,
        preserveBackup: pendingSheetEdits(rows.filter((r) => retired.has(r.sku)), state.baseline || []),
        before: (0, grid_1.digest)(source.grid),
    };
    state.exportPlan = plan;
    await ops.save(state);
    await ops.workbook.export(plan, source.rows, source.grid);
    await finishExport(state, ops);
}
async function pull(state, config, ops) {
    await recoverChanges(state, ops, config);
    if (state.exportPlan) {
        if (await ops.workbook.hasBackup(state.exportPlan.backupId))
            await finishExport(state, ops);
        else
            throw new catalog_1.Conflict("The previous export is incomplete. Retry Store to Sheet.");
    }
    if (!state.baseline)
        return;
    const started = new Date().toISOString();
    const source = await ops.workbook.read();
    const rows = (0, grid_1.parseGrid)(source.grid, config.headers, config.columns);
    if (!source.grid.length)
        throw new catalog_1.Conflict("The sheet header is missing.");
    const baselines = new Map(state.baseline.map((r) => [r.sku, r]));
    const duplicates = (0, grid_1.duplicateSkus)(rows);
    const issues = [];
    const previous = state.issues;
    const current = new Map((await ops.catalog()).map((r) => [r.sku, r]));
    if (state.intent) {
        const { sku, field, value } = state.intent;
        const row = baselines.get(sku);
        const native = current.get(sku);
        if (row &&
            native?.[field] === value &&
            row.variantId === native.variantId &&
            (field === "qty"
                ? row.levelId === native.levelId
                : row.priceId === native.priceId))
            acceptNativeField(row, native, field);
        else
            previous.push({
                sku,
                field,
                value,
                message: "Interrupted store write. Verify the native value before submitting a new edit.",
            });
        state.intent = null;
        await ops.save(state);
    }
    const patches = [];
    const rowIndices = new Map(source.grid.slice(1).map((r, index) => [r[0], index + 1]));
    if (config.twoWay !== false) {
        const previousCount = baselines.size;
        for (const row of rows) {
            const published = current.get(row.sku);
            if (published?.published &&
                !baselines.has(row.sku) &&
                !duplicates.has(row.sku)) {
                const enrolled = { ...published };
                baselines.set(row.sku, enrolled);
                state.baseline.push(enrolled);
            }
        }
        if (baselines.size !== previousCount)
            await ops.save(state);
    }
    const additions = config.twoWay === false
        ? []
        : Array.from(current.values()).filter((r) => r.published && !baselines.has(r.sku) && !rowIndices.has(r.sku));
    const displaced = state.displacedCells || [];
    state.displacedCells = displaced.filter((entry) => rows.some((r) => r.sku === entry.sku && r[entry.field] === entry.value));
    for (const row of rows) {
        const before = baselines.get(row.sku);
        if (!before || duplicates.has(row.sku)) {
            issues.push({
                sku: row.sku,
                message: duplicates.has(row.sku)
                    ? "Duplicate SKU."
                    : "Unknown or missing SKU.",
            });
            continue;
        }
        const native = current.get(row.sku);
        if (!native || native.variantId !== before.variantId) {
            issues.push({
                sku: row.sku,
                message: "SKU removed or reassigned in the store. Use Store to Sheet to refresh this row.",
            });
            continue;
        }
        for (const field of fields) {
            const value = row[field];
            const prior = before[field];
            const store = native[field];
            const displacedCell = state.displacedCells.find((entry) => entry.sku === row.sku &&
                entry.field === field &&
                entry.value === value);
            if (displacedCell) {
                issues.push({
                    sku: row.sku,
                    field,
                    message: "This cell changed during sync. Review its previous value in " +
                        displacedCell.backupTitle +
                        " and enter the intended value, or clear the cell before pushing.",
                });
                continue;
            }
            if (store === null && prior !== null) {
                issues.push({
                    sku: row.sku,
                    field,
                    message: field === "price"
                        ? "The base price mapping is missing. Restore it or refresh the sheet."
                        : "The inventory mapping at this location is missing. Restore it or refresh the sheet.",
                });
                continue;
            }
            if (value === prior || blank(value)) {
                if (value === prior && prior === store)
                    acceptNativeField(before, native, field);
                if (config.twoWay !== false &&
                    ((0, grid_1.validNumber)(field, store, config.currencyDigits) ||
                        (field === "price" && store === 0))) {
                    if (store !== prior)
                        patches.push({
                            native,
                            field,
                            rowIndex: rowIndices.get(row.sku),
                            before: blank(value) ? null : prior,
                            after: store,
                        });
                    else
                        acceptNativeField(before, native, field);
                }
                continue;
            }
            if (!(0, grid_1.validNumber)(field, value, config.currencyDigits) &&
                !(field === "price" && value === 0 && store === 0)) {
                issues.push({
                    sku: row.sku,
                    field,
                    message: "Enter a valid numeric value.",
                });
                continue;
            }
            const held = previous.find((i) => i.sku === row.sku && i.field === field && i.value === value);
            if (held && store !== value) {
                issues.push(held);
                continue;
            }
            if (store !== prior && store !== value) {
                issues.push({
                    sku: row.sku,
                    field,
                    message: "Sheet has " +
                        value +
                        ", store has " +
                        (store ?? "no mapped value") +
                        ". Enter the current store value to accept it. You can then submit a new edit.",
                });
                continue;
            }
            const edit = { sku: row.sku, field, value };
            state.intent = edit;
            await ops.checkpoint(edit);
            let receipt;
            try {
                const version = await ops.apply(before, native, field, value, state.lastRead);
                if (field === "qty" && version)
                    before.stockVersion = version;
                const time = new Date().toISOString();
                receipt = {
                    ...edit,
                    applied: true,
                    time,
                    before: native[field],
                    stockVersion: version || undefined,
                };
                state.recent = [
                    {
                        sku: row.sku,
                        field,
                        before: native[field],
                        after: value,
                        time,
                    },
                    ...state.recent,
                ].slice(0, 100);
                before[field] = value;
                native[field] = value;
            }
            catch (error) {
                if (!(error instanceof catalog_1.Conflict))
                    throw error;
                const issue = { ...edit, message: error.message };
                issues.push(issue);
                receipt = { ...edit, issue };
            }
            await ops.checkpoint(receipt);
            state.intent = null;
        }
    }
    state.issues = issues;
    state.lastRead = started;
    state.lastError = null;
    if (patches.length || additions.length) {
        const plan = {
            ...newBackup(),
            patches,
            additions,
            appendAt: source.grid.length,
            gridRows: source.rows,
        };
        state.sheetPlan = plan;
        await ops.save(state);
        await ops.workbook.writeChanges(plan);
        await finishChanges(state, ops, plan);
    }
    else {
        await ops.save(state);
    }
    if (ops.report) {
        const checked = source.grid.map((row) => [...row]);
        for (const patch of patches)
            checked[patch.rowIndex][patch.field === "price" ? 1 : 2] = patch.after;
        for (const row of additions)
            checked.push([row.sku, row.price, row.qty]);
        await ops.report((0, row_status_1.rowReports)(checked, current, [
            ...issues,
            ...(state.displacedCells ?? []).map((cell) => ({
                sku: cell.sku,
                field: cell.field,
                message: "Review the concurrent edit in " + cell.backupTitle + ".",
            })),
        ]));
    }
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZW5naW5lLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZW5naW5lLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7O0FBK0pBLG9DQTJCQztBQUVELHNDQWFDO0FBRUQsb0JBd0RDO0FBRUQsb0JBa1FDO0FBdmdCRCw2Q0FBeUQ7QUFDekQsNkNBQW1EO0FBQ25ELHVDQUFvQztBQUNwQyxpQ0FBc0U7QUFvQ3RFLE1BQU0sTUFBTSxHQUFZLENBQUMsT0FBTyxFQUFFLEtBQUssQ0FBQyxDQUFBO0FBQ3hDLE1BQU0sS0FBSyxHQUFHLENBQUMsQ0FBVSxFQUFFLEVBQUUsQ0FBQyxDQUFDLEtBQUssSUFBSSxJQUFJLENBQUMsS0FBSyxFQUFFLENBQUE7QUFDcEQsTUFBTSxpQkFBaUIsR0FBRyxDQUFDLElBQWdCLEVBQUUsT0FBcUIsRUFBRSxFQUFFO0lBQ3BFLE1BQU0sR0FBRyxHQUFHLElBQUksR0FBRyxDQUFDLE9BQU8sQ0FBQyxHQUFHLENBQUMsQ0FBQyxDQUFDLEVBQUUsRUFBRSxDQUFDLENBQUMsQ0FBQyxDQUFDLEdBQUcsRUFBRSxDQUFDLENBQUMsQ0FBQyxDQUFDLENBQUE7SUFDbkQsT0FBTyxDQUNMLElBQUEsb0JBQWEsRUFBQyxJQUFJLENBQUMsQ0FBQyxJQUFJLEdBQUcsQ0FBQztRQUM1QixJQUFJLENBQUMsSUFBSSxDQUFDLENBQUMsQ0FBQyxFQUFFLEVBQUU7WUFDZCxNQUFNLEtBQUssR0FBRyxHQUFHLENBQUMsR0FBRyxDQUFDLENBQUMsQ0FBQyxHQUFHLENBQUMsQ0FBQTtZQUM1QixPQUFPLENBQUMsS0FBSyxJQUFJLE1BQU0sQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLEVBQUUsRUFBRSxDQUFDLENBQUMsS0FBSyxDQUFDLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLENBQUMsS0FBSyxLQUFLLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQTtRQUN4RSxDQUFDLENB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