"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.moduleFor = void 0;
exports.status = status;
exports.adminStatus = adminStatus;
exports.synchronize = synchronize;
const sync_changes_1 = require("../workflows/sync-changes");
const grid_1 = require("./grid");
const utils_1 = require("@medusajs/framework/utils");
const catalog_1 = require("./catalog");
const journal_1 = require("./journal");
const engine_1 = require("./engine");
const google_1 = require("./google");
const types_1 = require("./types");
const settings_1 = require("./settings");
var settings_2 = require("./settings");
Object.defineProperty(exports, "moduleFor", { enumerable: true, get: function () { return settings_2.moduleFor; } });
async function load(service, id) {
    const [record] = await service.listSheetSyncStates({ id });
    return record ? record.data : (0, types_1.initialState)();
}
async function status(scope) {
    const { service, config, id, credentials } = await (0, settings_1.runtime)(scope);
    const state = await load(service, id);
    return {
        configured: !!credentials && !!config.spreadsheetId && !!config.locationId,
        automatic: config.automatic,
        initialized: !!state.baseline,
        twoWay: config.twoWay !== false,
        locationId: config.locationId,
        rows: state.baseline?.length || 0,
        lastPush: state.lastPush,
        lastRead: state.lastRead,
        pendingExport: state.exportPlan?.backupTitle ?? null,
        lastError: state.lastError,
        backup: state.backup,
        recent: state.recent,
        issues: state.issues,
    };
}
async function adminStatus(req) {
    const { authorize } = (0, settings_1.moduleFor)(req.scope).config;
    return {
        ...(await status(req.scope)),
        canPush: await authorize(req, "push"),
        canPull: await authorize(req, "pull"),
    };
}
async function synchronize(scope, direction, cancelExport, trigger) {
    return (0, settings_1.locked)(scope, async () => {
        const { service, config, id, credentials } = await (0, settings_1.runtime)(scope);
        const automatic = direction === "reconcile" || direction === "store-event";
        if (automatic &&
            (!config.automatic || (direction === "store-event" && !config.twoWay)))
            return;
        if (!credentials || !config.spreadsheetId || !config.locationId) {
            if (automatic)
                return;
            throw new catalog_1.Conflict("Save a workbook, service-account key and stock location in Settings before syncing.");
        }
        const [record] = await service.listSheetSyncStates({ id });
        let persisted = !!record;
        const state = record
            ? record.data
            : (0, types_1.initialState)();
        const journal = await (0, journal_1.openJournal)(service, id, state);
        const save = async (state, fold = true) => {
            await service.checkpointBinding(id, state, persisted, fold ? [...journal.ids] : []);
            persisted = true;
            if (fold)
                journal.ids.clear();
        };
        if (direction !== "push" && !state.baseline && !state.exportPlan) {
            if (direction === "pull")
                throw new catalog_1.Conflict("Run Store to Sheet once to populate the linked tab.");
            return;
        }
        try {
            let headers = state.headers;
            if (!headers) {
                const location = await scope
                    .resolve(utils_1.Modules.STOCK_LOCATION)
                    .retrieveStockLocation(config.locationId);
                headers = [
                    "SKU",
                    "Price (" + config.currencyCode.toUpperCase() + ")",
                    location.name + " (Qty)",
                ];
            }
            state.headers = headers;
            const currency = await scope
                .resolve(utils_1.Modules.CURRENCY)
                .retrieveCurrency(config.currencyCode);
            const digits = "decimal_digits" in currency ? currency.decimal_digits : undefined;
            if (typeof digits !== "number" ||
                !Number.isInteger(digits) ||
                digits < 0 ||
                digits > 100)
                throw new catalog_1.Conflict("The selected currency has no supported decimal precision.");
            const resolved = {
                ...config,
                currencyDigits: digits,
                headers: config.columnHeaders ?? headers,
                twoWay: direction === "pull" ? false : config.twoWay !== false,
            };
            const workbook = new google_1.Workbook(resolved, credentials);
            await workbook.checkActive();
            const ops = {
                workbook,
                report: async (reports) => {
                    try {
                        await workbook.writeStatuses(reports);
                    }
                    catch (error) {
                        if (error instanceof google_1.WorkbookUnavailable ||
                            error instanceof grid_1.HeaderMismatch)
                            throw error;
                        throw new catalog_1.Conflict("Store changes were checked, but the Sync status column could not be updated. Check worksheet edit access and retry.");
                    }
                },
                catalog: () => (0, catalog_1.catalog)(scope, config),
                notificationId: trigger?.notificationId,
                retryPrice: trigger?.retryPrice,
                manualPull: direction === "pull" && !trigger?.retryPrice,
                scheduled: direction === "reconcile" && !trigger?.notificationId,
                batch: sync_changes_1.runChanges.bind(null, scope, trigger?.notificationId ?? direction),
                apply: catalog_1.applyValue.bind(null, scope, resolved),
                checkpoint: journal.checkpoint,
                save,
            };
            if (cancelExport !== undefined && direction === "push")
                await (0, engine_1.abandonExport)(state, ops, cancelExport);
            else if (direction === "push") {
                await (0, engine_1.push)(state, resolved, ops);
                await ops.report((state.baseline || []).map((row) => ({
                    values: [row.sku, row.price, row.qty],
                    message: "Exported to sheet",
                })));
            }
            else
                await (0, engine_1.pull)(state, resolved, ops);
        }
        catch (error) {
            state.lastError =
                error instanceof catalog_1.Conflict ||
                    error instanceof google_1.WorkbookUnavailable ||
                    error instanceof grid_1.HeaderMismatch
                    ? error.message
                    : "Sync failed. Check the workbook, Google access and worker logs.";
            await save(state, false);
            if (error instanceof google_1.WorkbookUnavailable ||
                error instanceof grid_1.HeaderMismatch)
                throw new catalog_1.Conflict(error.message);
            throw error instanceof catalog_1.Conflict ? error : new Error(state.lastError);
        }
    });
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2VydmljZS5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvc2VydmljZS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7Ozs7QUFBQSw0REFBc0Q7QUFDdEQsaUNBQXVDO0FBT3ZDLHFEQUFtRDtBQUVuRCx1Q0FBeUQ7QUFDekQsdUNBQXVDO0FBQ3ZDLHFDQUFvRDtBQUNwRCxxQ0FBd0Q7QUFDeEQsbUNBQTRFO0FBRTVFLHlDQUF1RDtBQUN2RCx1Q0FBc0M7QUFBN0IscUdBQUEsU0FBUyxPQUFBO0FBQ2xCLEtBQUssVUFBVSxJQUFJLENBQUMsT0FBeUIsRUFBRSxFQUFVO0lBQ3ZELE1BQU0sQ0FBQyxNQUFNLENBQUMsR0FBRyxNQUFNLE9BQU8sQ0FBQyxtQkFBbUIsQ0FBQyxFQUFFLEVBQUUsRUFBRSxDQUFDLENBQUE7SUFDMUQsT0FBTyxNQUFNLENBQUMsQ0FBQyxDQUFFLE1BQU0sQ0FBQyxJQUE2QixDQUFDLENBQUMsQ0FBQyxJQUFBLG9CQUFZLEdBQUUsQ0FBQTtBQUN4RSxDQUFDO0FBQ00sS0FBSyxpQkFBaUIsS0FBc0I7SUFDakQsTUFBTSxFQUFFLE9BQU8sRUFBRSxNQUFNLEVBQUUsRUFBRSxFQUFFLFdBQVcsRUFBRSxHQUFHLE1BQU0sSUFBQSxrQkFBTyxFQUFDLEtBQUssQ0FBQyxDQUFBO0lBQ2pFLE1BQU0sS0FBSyxHQUFHLE1BQU0sSUFBSSxDQUFDLE9BQU8sRUFBRSxFQUFFLENBQUMsQ0FBQTtJQUNyQyxPQUFPO1FBQ0wsVUFBVSxFQUFFLENBQUMsQ0FBQyxXQUFXLElBQUksQ0FBQyxDQUFDLE1BQU0sQ0FBQyxhQUFhLElBQUksQ0FBQyxDQUFDLE1BQU0sQ0FBQyxVQUFVO1FBQzFFLFNBQVMsRUFBRSxNQUFNLENBQUMsU0FBUztRQUMzQixXQUFXLEVBQUUsQ0FBQyxDQUFDLEtBQUssQ0FBQyxRQUFRO1FBQzdCLE1BQU0sRUFBRSxNQUFNLENBQUMsTUFBTSxLQUFLLEtBQUs7UUFDL0IsVUFBVSxFQUFFLE1BQU0sQ0FBQyxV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