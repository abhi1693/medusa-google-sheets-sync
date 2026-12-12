"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.finishExport = finishExport;
exports.abandonExport = abandonExport;
exports.push = push;
exports.pull = pull;
const row_status_1 = require("./row-status");
const node_crypto_1 = require("node:crypto");
const retry_1 = require("./retry");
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
// Inventory links are valid only within a live Medusa lookup. Keep the
// count and version for detecting concurrent changes, never a write target.
function syncRow(row) {
    const { sku, variantId, published, priceId, priceSetId, price, qty, stockVersion, } = row;
    return {
        sku,
        variantId,
        published,
        priceId,
        priceSetId,
        price,
        qty,
        stockVersion,
    };
}
function acceptNativeField(before, native, field) {
    before[field] = native[field];
    if (field === "price") {
        before.priceId = native.priceId;
        before.priceSetId = native.priceSetId;
    }
    else {
        before.stockVersion = native.stockVersion;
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
            (0, grid_1.sheetNumber)(source[patch.field === "price" ? 1 : 2]) === patch.before) {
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
        catalog: catalog.map(syncRow),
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
    state.baseline = state.baseline.map(syncRow);
    const baselines = new Map(state.baseline.map((r) => [r.sku, r]));
    const duplicates = (0, grid_1.duplicateSkus)(rows);
    const issues = [];
    const previous = state.issues;
    const current = new Map((await ops.catalog()).map((r) => [r.sku, r]));
    if (state.intent) {
        const { sku, field, value, creatingPrice } = state.intent;
        const row = baselines.get(sku);
        const native = current.get(sku);
        if (row &&
            native?.[field] === value &&
            row.variantId === native.variantId &&
            (field === "qty"
                ? !(0, catalog_1.stockMappingProblem)(native)
                : creatingPrice
                    ? !!native.priceId &&
                        !!row.priceSetId &&
                        row.priceSetId === native.priceSetId
                    : row.priceId === native.priceId))
            acceptNativeField(row, native, field);
        else {
            const i = previous.findIndex((issue) => issue.sku === sku && issue.field === field);
            if (i >= 0)
                previous.splice(i, 1);
            previous.push((0, retry_1.interrupted)(state.intent));
        }
        state.intent = null;
        await ops.save(state);
    }
    const pending = [];
    const patches = [];
    const rowIndices = new Map(source.grid.slice(1).map((r, index) => [r[0], index + 1]));
    if (config.twoWay !== false) {
        const previousCount = baselines.size;
        for (const row of rows) {
            const published = current.get(row.sku);
            if (published?.published &&
                !baselines.has(row.sku) &&
                !duplicates.has(row.sku)) {
                const enrolled = syncRow(published);
                baselines.set(row.sku, enrolled);
                state.baseline.push(enrolled);
            }
        }
        if (baselines.size !== previousCount)
            await ops.save(state);
    }
    const additions = config.twoWay === false
        ? []
        : Array.from(current.values())
            .filter((r) => r.published && !baselines.has(r.sku) && !rowIndices.has(r.sku))
            .map(syncRow);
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
            if (field === "qty") {
                const problem = (0, catalog_1.stockMappingProblem)(native);
                if (problem) {
                    if (!blank(value) || prior !== null)
                        issues.push({ sku: row.sku, field, message: problem });
                    continue;
                }
            }
            // An unchanged sheet value must not undo a deliberate price deletion.
            const createPrice = field === "price" &&
                store === null &&
                !!native.priceSetId &&
                native.priceSetId === before.priceSetId &&
                value !== prior &&
                (0, grid_1.validNumber)("price", value, config.currencyDigits);
            if (store === null && prior !== null && !createPrice) {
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
                            native: syncRow(native),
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
            if (store === value) {
                acceptNativeField(before, native, field);
                continue;
            }
            const selected = ops.retryPrice?.sku === row.sku &&
                field === "price" &&
                ops.retryPrice.value === value;
            if (held &&
                !selected &&
                (!ops.scheduled ||
                    held.retryAt === undefined ||
                    held.retryAt > Date.now())) {
                issues.push(held);
                continue;
            }
            if (held &&
                field === "qty" &&
                before.stockVersion &&
                before.stockVersion !== native.stockVersion) {
                issues.push({
                    sku: row.sku,
                    field,
                    value,
                    message: "Inventory changed since the interrupted write. Review the current count.",
                });
                continue;
            }
            // A newly linked empty level can receive its first count. Keep the
            // last-read cutoff so a recent sale to zero cannot be overwritten.
            const initialCount = field === "qty" && prior === null && store === 0;
            if (store !== prior && store !== value && !createPrice && !initialCount) {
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
            const edit = {
                sku: row.sku,
                field,
                value,
                attempts: held ? (held.attempts ?? 1) + 1 : 1,
                observedSince: held?.observedSince === undefined
                    ? state.lastRead
                    : held.observedSince,
                ...(createPrice ? { creatingPrice: true } : {}),
            };
            pending.push({ edit, before, native });
        }
    }
    if (ops.retryPrice) {
        if (pending.length !== 1 ||
            pending[0].edit.sku !== ops.retryPrice.sku ||
            pending[0].edit.field !== "price" ||
            pending[0].edit.value !== ops.retryPrice.value ||
            patches.length ||
            additions.length)
            throw new catalog_1.Conflict("The selected price is no longer the only pending edit.");
    }
    // A scheduled retry must never piggyback on a new edit.
    if (pending.some(({ edit }) => edit.attempts === 1) ||
        patches.length ||
        additions.length) {
        for (let i = pending.length - 1; i >= 0; i--) {
            const { edit } = pending[i];
            if (edit.attempts === 1)
                continue;
            const prior = previous.find((issue) => issue.sku === edit.sku &&
                issue.field === edit.field &&
                issue.value === edit.value);
            if (prior) {
                issues.push(prior);
                pending.splice(i, 1);
            }
        }
    }
    const changes = [
        ...pending.map(({ edit: { sku, field, value } }) => ({
            sku,
            field,
            value,
            target: "store",
        })),
        ...patches.map(({ native, field, after }) => ({
            sku: native.sku,
            field,
            value: after,
            target: "sheet",
        })),
        ...additions.map(({ sku }) => ({ sku, target: "append" })),
    ];
    const applyField = async (target) => {
        let applied = 0;
        const failed = [];
        for (const { edit, before, native } of pending) {
            if (edit.field !== target)
                continue;
            const { sku, field, value } = edit;
            state.intent = edit;
            await ops.checkpoint(edit);
            let receipt;
            try {
                const version = await ops.apply(field === "qty" && before.qty === null && native.qty === 0
                    ? { ...before, qty: 0 }
                    : before, native, field, value, edit.observedSince ?? null);
                if (field === "qty" && version)
                    native.stockVersion = version;
                const time = new Date().toISOString();
                receipt = {
                    ...edit,
                    applied: true,
                    ...(field === "price" ? { priceId: native.priceId } : {}),
                    time,
                    before: native[field],
                    stockVersion: version || undefined,
                };
            }
            catch (error) {
                const issue = (0, retry_1.writeIssue)(edit, error);
                issues.push(issue);
                failed.push({ sku, field, message: issue.message });
                receipt = { ...edit, issue };
            }
            await ops.checkpoint(receipt);
            if (receipt.applied && receipt.time) {
                applied++;
                state.recent = [
                    {
                        sku,
                        field,
                        before: native[field],
                        after: value,
                        time: receipt.time,
                    },
                    ...state.recent,
                ].slice(0, 100);
                native[field] = value;
                acceptNativeField(before, native, field);
            }
            state.intent = null;
        }
        return { applied, failed };
    };
    const saveChanges = async () => {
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
        return { patched: patches.length, added: additions.length };
    };
    const report = async () => {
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
        return { issues: issues.length };
    };
    const steps = {
        prices: () => applyField("price"),
        quantities: () => applyField("qty"),
        saveChanges,
        report,
    };
    if ((changes.length || ops.notificationId) && ops.batch)
        await ops.batch(changes, steps);
    else {
        await steps.prices();
        await steps.quantities();
        await steps.saveChanges();
        await steps.report();
    }
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZW5naW5lLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZW5naW5lLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7O0FBa01BLG9DQTJCQztBQUVELHNDQWFDO0FBRUQsb0JBd0RDO0FBRUQsb0JBeVpDO0FBanNCRCw2Q0FBeUQ7QUFDekQsNkNBQW1EO0FBQ25ELG1DQUFpRDtBQUNqRCx1Q0FBeUQ7QUFDekQsaUNBTWU7QUE2Q2YsTUFBTSxNQUFNLEdBQVksQ0FBQyxPQUFPLEVBQUUsS0FBSyxDQUFDLENBQUE7QUFDeEMsTUFBTSxLQUFLLEdBQUcsQ0FBQyxDQUFVLEVBQUUsRUFBRSxDQUFDLENBQUMsS0FBSyxJQUFJLElBQUksQ0FBQyxLQUFLLEVBQUUsQ0FBQTtBQUNwRCxNQUFNLGlCQUFpQixHQUFHLENBQUMsSUFBZ0IsRUFBRSxPQUFrQixFQUFFLEVBQUU7SUFDakUsTUFBTSxHQUFHLEdBQUcsSUFBSSxHQUFHLENBQUMsT0FBTyxDQUFDLEdBQUcsQ0FBQyxDQUFDLENBQUMsRUFBRSxFQUFFLENBQUMsQ0FBQyxDQUFDLENBQUMsR0FBRyxFQUFFLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQTtJQUNuRCxPQUFPLENBQ0wsSUFBQSxvQkFBYSxFQUFDLElBQUksQ0FBQyxDQUFDLElBQUksR0FBRyxDQUFDO1FBQzVCLElBQUksQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLEVBQUUsRUFBRTtZQUNkLE1BQU0sS0FBSyxHQUFHLEdBQUcsQ0FBQyxHQUFHLENBQUMsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxDQUFBO1lBQzVCLE9BQU8sQ0FBQyxLQUFLLElBQUksTUFBTSxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsRUFBRSxFQUFFLENBQUMsQ0FBQyxLQUFLLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQyxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsQ0FBQyxLQUFLLEtBQUssQ0FBQyxDQUFDLENBQUMsQ0FBQyxDQUFBO1FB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