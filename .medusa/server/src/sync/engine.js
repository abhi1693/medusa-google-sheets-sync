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
        const { sku, field, value, creatingPrice } = state.intent;
        const row = baselines.get(sku);
        const native = current.get(sku);
        if (row &&
            native?.[field] === value &&
            row.variantId === native.variantId &&
            (field === "qty"
                ? !(0, catalog_1.stockMappingProblem)(row, native)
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
            if (field === "qty") {
                const problem = (0, catalog_1.stockMappingProblem)(before, native);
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
            if (store !== prior && store !== value && !createPrice) {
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
                const version = await ops.apply(before, native, field, value, edit.observedSince ?? null);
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZW5naW5lLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZW5naW5lLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7O0FBOEtBLG9DQTJCQztBQUVELHNDQWFDO0FBRUQsb0JBd0RDO0FBRUQsb0JBZ1pDO0FBcHFCRCw2Q0FBeUQ7QUFDekQsNkNBQW1EO0FBQ25ELG1DQUFpRDtBQUNqRCx1Q0FBeUQ7QUFDekQsaUNBTWU7QUE0Q2YsTUFBTSxNQUFNLEdBQVksQ0FBQyxPQUFPLEVBQUUsS0FBSyxDQUFDLENBQUE7QUFDeEMsTUFBTSxLQUFLLEdBQUcsQ0FBQyxDQUFVLEVBQUUsRUFBRSxDQUFDLENBQUMsS0FBSyxJQUFJLElBQUksQ0FBQyxLQUFLLEVBQUUsQ0FBQTtBQUNwRCxNQUFNLGlCQUFpQixHQUFHLENBQUMsSUFBZ0IsRUFBRSxPQUFxQixFQUFFLEVBQUU7SUFDcEUsTUFBTSxHQUFHLEdBQUcsSUFBSSxHQUFHLENBQUMsT0FBTyxDQUFDLEdBQUcsQ0FBQyxDQUFDLENBQUMsRUFBRSxFQUFFLENBQUMsQ0FBQyxDQUFDLENBQUMsR0FBRyxFQUFFLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQTtJQUNuRCxPQUFPLENBQ0wsSUFBQSxvQkFBYSxFQUFDLElBQUksQ0FBQyxDQUFDLElBQUksR0FBRyxDQUFDO1FBQzVCLElBQUksQ0FBQyxJQUFJLENBQUMsQ0FBQyxDQUFDLEVBQUUsRUFBRTtZQUNkLE1BQU0sS0FBSyxHQUFHLEdBQUcsQ0FBQyxHQUFHLENBQUMsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxDQUFBO1lBQzVCLE9BQU8sQ0FBQyxLQUFLLElBQUksTUFBTSxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsRUFBRSxFQUFFLENBQUMsQ0FBQyxLQUFLLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQyxDQUFDLElBQUksQ0FBQyxDQUFDLENBQUMsQ0FBQyxLQUFLLEtBQUssQ0FBQyxDQUFDLENBQUMsQ0FBQyxDQUFBO1FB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