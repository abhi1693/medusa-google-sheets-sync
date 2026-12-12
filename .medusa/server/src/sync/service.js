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
async function synchronize(scope, direction, level, cancelExport, trigger) {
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
        if (level &&
            !state.sheetPlan &&
            !state.baseline?.some((row) => row.levelId === level.id && row.qty !== level.qty))
            return;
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2VydmljZS5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3NlcnZpY2UudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBc0JBLHdCQWtCQztBQUNELGtDQU9DO0FBRUQsa0NBa0pDO0FBcE1ELDREQUFzRDtBQUN0RCxpQ0FBdUM7QUFPdkMscURBQW1EO0FBRW5ELHVDQUF5RDtBQUN6RCx1Q0FBdUM7QUFDdkMscUNBQW9EO0FBQ3BELHFDQUF3RDtBQUN4RCxtQ0FBNEU7QUFFNUUseUNBQXVEO0FBQ3ZELHVDQUFzQztBQUE3QixxR0FBQSxTQUFTLE9BQUE7QUFDbEIsS0FBSyxVQUFVLElBQUksQ0FBQyxPQUF5QixFQUFFLEVBQVU7SUFDdkQsTUFBTSxDQUFDLE1BQU0sQ0FBQyxHQUFHLE1BQU0sT0FBTyxDQUFDLG1CQUFtQixDQUFDLEVBQUUsRUFBRSxFQUFFLENBQUMsQ0FBQTtJQUMxRCxPQUFPLE1BQU0sQ0FBQyxDQUFDLENBQUUsTUFBTSxDQUFDLElBQTZCLENBQUMsQ0FBQyxDQUFDLElBQUEsb0JBQVksR0FBRSxDQUFBO0FBQ3hFLENBQUM7QUFDTSxLQUFLLFVBQVUsTUFBTSxDQUFDLEtBQXNCO0lBQ2pELE1BQU0sRUFBRSxPQUFPLEVBQUUsTUFBTSxFQUFFLEVBQUUsRUFBRSxXQUFXLEVBQUUsR0FBRyxNQUFNLElBQUEsa0JBQU8sRUFBQyxLQUFLLENBQUMsQ0FBQTtJQUNqRSxNQUFNLEtBQUssR0FBRyxNQUFNLElBQUksQ0FBQyxPQUFPLEVBQUUsRUFBRSxDQUFDLENBQUE7SUFDckMsT0FBTztRQUNMLFVBQVUsRUFBRSxDQUFDLENBQUMsV0FBVyxJQUFJLENBQUMsQ0FBQyxNQUFNLENBQUMsYUFBYSxJQUFJLENBQUMsQ0FBQyxNQUFNLENBQUMsVUFBVTtRQUMxRSxTQUFTLEVBQUUsTUFBTSxDQUFDLFNBQVM7UUFDM0IsV0FBVyxFQUFFLENBQUMsQ0FBQyxLQUFLLENBQUMsUUFBUTtRQUM3QixNQUFNLEVBQUUsTUFBTSxDQUFDLE1BQU0sS0FBSyxLQUFLO1FBQy9CLFVBQVUsRUFBRSxNQUFNLENBQUMsVUFBVTtRQUM3QixJQUFJLEVBQUUsS0FBSyxDQUFDLFFBQVEsRUFBRSxNQUFNLElBQUksQ0FBQztRQUNqQyxRQUFRLEVBQUUsS0FBSyxDQUFDLFFBQVE7UUFDeEIsUUFBUSxFQUFFLEtBQUssQ0FBQyxRQUFRO1FBQ3hCLGFBQWEsRUFBRSxLQUFLLENBQUMsVUFBVSxFQUFFLFdBQVcsSUFBSSxJQUFJO1FBQ3BELFNBQVMsRUFBRSxLQUFLLENBQUMsU0FBUztRQUMxQixNQUFNLEVBQUUsS0FBSyxDQUFDLE1BQU07UUFDcEIsTUFBTSxFQUFFLEtBQUssQ0FBQyxNQUFNO1FBQ3BCLE1BQU0sRUFBRSxLQUFLLENBQUMsTUFBTTtLQUNyQixDQUFBO0FBQ0gsQ0FBQztBQUNNLEtBQUssVUFBVSxXQUFXLENBQUMsR0FBK0I7SUFDL0QsTUFBTSxFQUFFLFNBQVMsRUFBRSxHQUFHLElBQUEsb0JBQVMsRUFBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUMsTUFBTSxDQUFBO0lBQ2pELE9BQU87UUFDTCxHQUFHLENBQUMsTUFBTSxNQUFNLENBQUMsR0FBRyxDQUFDLEtBQUssQ0FBQyxDQUFDO1FBQzVCLE9BQU8sRUFBRSxNQUFNLFNBQVMsQ0FBQyxHQUFHLEVBQUUsTUFBTSxDQUFDO1FBQ3JDLE9BQU8sRUFBRSxNQUFNLFNBQVMsQ0FBQyxHQUFHLEVBQUUsTUFBTSxDQUFDO0tBQ3RDLENBQUE7QUFDSCxDQUFDO0FBRU0sS0FBSyxVQUFVLFdBQVcsQ0FDL0IsS0FBc0IsRUFDdEIsU0FBd0QsRUFDeEQsS0FBbUMsRUFDbkMsWUFBcUIsRUFDckIsT0FHQztJQUVELE9BQU8sSUFBQSxpQkFBTSxFQUFDLEtBQUssRUFBRSxLQUFLLElBQUksRUFBRTtRQUM5QixNQUFNLEVBQUUsT0FBTyxFQUFFLE1BQU0sRUFBRSxFQUFFLEVBQUUsV0FBVyxFQUFFLEdBQUcsTUFBTSxJQUFBLGtCQUFPLEVBQUMsS0FBSyxDQUFDLENBQUE7UUFDakUsTUFBTSxTQUFTLEdBQUcsU0FBUyxLQUFLLFdBQVcsSUFBSSxTQUFTLEtBQUssYUFBYSxDQUFBO1FBQzFFLElBQ0UsU0FBUztZQUNULENBQUMsQ0FBQyxNQUFNLENBQUMsU0FBUyxJQUFJLENBQUMsU0FBUyxLQUFLLGFBQWEsSUFBSSxDQUFDLE1BQU0sQ0FBQyxNQUFNLENBQUMsQ0FBQztZQUV0RSxPQUFNO1FBQ1IsSUFBSSxDQUFDLFdBQVcsSUFBSSxDQUFDLE1BQU0sQ0FBQyxhQUFhLElBQUksQ0FBQyxNQUFNLENBQUMsVUFBVSxFQUFFLENBQUM7WUFDaEUsSUFBSSxTQUFTO2dCQUFFLE9BQU07WUFDckIsTUFBTSxJQUFJLGtCQUFRLENBQ2hCLHFGQUFxRixDQUN0RixDQUFBO1FBQ0gsQ0FBQztRQUNELE1BQU0sQ0FBQyxNQUFNLENBQUMsR0FBRyxNQUFNLE9BQU8sQ0FBQyxtQkFBbUIsQ0FBQyxFQUFFLEVBQUUsRUFBRSxDQUFDLENBQUE7UUFDMUQsSUFBSSxTQUFTLEdBQUcsQ0FBQyxDQUFDLE1BQU0sQ0FBQTtRQUN4QixNQUFNLEtBQUssR0FBRyxNQUFNO1lBQ2xCLENBQUMsQ0FBRSxNQUFNLENBQUMsSUFBNkI7WUFDdkMsQ0FBQyxDQUFDLElBQUEsb0JBQVksR0FBRSxDQUFBO1FBQ2xCLElBQ0UsS0FBSztZQUNMLENBQUMsS0FBSyxDQUFDLFNBQVM7WUFDaEIsQ0FBQyxLQUFLLENBQUMsUUFBUSxFQUFFLElBQUksQ0FDbkIsQ0FBQyxHQUFHLEVBQUUsRUFBRSxDQUFDLEdBQUcsQ0FBQyxPQUFPLEtBQUssS0FBSyxDQUFDLEVBQUUsSUFBSSxHQUFHLENBQUMsR0FBRyxLQUFLLEtBQUssQ0FBQyxHQUFHLENBQzNEO1lBRUQsT0FBTTtRQUNSLE1BQU0sT0FBTyxHQUFHLE1BQU0sSUFBQSxxQkFBVyxFQUFDLE9BQU8sRUFBRSxFQUFFLEVBQUUsS0FBSyxDQUFDLENBQUE7UUFDckQsTUFBTSxJQUFJLEdBQUcsS0FBSyxFQUFFLEtBQWdCLEVBQUUsSUFBSSxHQUFHLElBQUksRUFBRSxFQUFFO1lBQ25ELE1BQU0sT0FBTyxDQUFDLGlCQUFpQixDQUM3QixFQUFFLEVBQ0YsS0FBSyxFQUNMLFNBQVMsRUFDVCxJQUFJLENBQUMsQ0FBQyxDQUFDLENBQUMsR0FBRyxPQUFPLENBQUMsR0FBRyxDQUFDLENBQUMsQ0FBQyxDQUFDLEVBQUUsQ0FDN0IsQ0FBQTtZQUNELFNBQVMsR0FBRyxJQUFJLENBQUE7WUFDaEIsSUFBSSxJQUFJO2dCQUFFLE9BQU8sQ0FBQyxHQUFHLENBQUMsS0FBSyxFQUFFLENBQUE7UUFDL0IsQ0FBQyxDQUFBO1FBQ0QsSUFBSSxTQUFTLEtBQUssTUFBTSxJQUFJLENBQUMsS0FBSyxDQUFDLFFBQVEsSUFBSSxDQUFDLEtBQUssQ0FBQyxVQUFVLEVBQUUsQ0FBQztZQUNqRSxJQUFJLFNBQVMsS0FBSyxNQUFNO2dCQUN0QixNQUFNLElBQUksa0JBQVEsQ0FDaEIscURBQXFELENBQ3RELENBQUE7WUFDSCxPQUFNO1FBQ1IsQ0FBQztRQUNELElBQUksQ0FBQztZQUNILElBQUksT0FBTyxHQUFHLEtBQUssQ0FBQyxPQUFPLENBQUE7WUFDM0IsSUFBSSxDQUFDLE9BQU8sRUFBRSxDQUFDO2dCQUNiLE1BQU0sUUFBUSxHQUFHLE1BQU0sS0FBSztxQkFDekIsT0FBTyxDQUF3QixlQUFPLENBQUMsY0FBYyxDQUFDO3FCQUN0RCxxQkFBcUIsQ0FBQyxNQUFNLENBQUMsVUFBVSxDQUFDLENBQUE7Z0JBQzNDLE9BQU8sR0FBRztvQkFDUixLQUFLO29CQUNMLFNBQVMsR0FBRyxNQUFNLENBQUMsWUFBWSxDQUFDLFdBQVcsRUFBRSxHQUFHLEdBQUc7b0JBQ25ELFFBQVEsQ0FBQyxJQUFJLEdBQUcsUUFBUTtpQkFDekIsQ0FBQTtZQUNILENBQUM7WUFDRCxLQUFLLENBQUMsT0FBTyxHQUFHLE9BQU8sQ0FBQTtZQUN2QixNQUFNLFFBQVEsR0FBRyxNQUFNLEtBQUs7aUJBQ3pCLE9BQU8sQ0FBeUIsZUFBTyxDQUFDLFFBQVEsQ0FBQztpQkFDakQsZ0JBQWdCLENBQUMsTUFBTSxDQUFDLFlBQVksQ0FBQyxDQUFBO1lBQ3hDLE1BQU0sTUFBTSxHQUNWLGdCQUFnQixJQUFJLFFBQVEsQ0FBQyxDQUFDLENBQUMsUUFBUSxDQUFDLGNBQWMsQ0FBQyxDQUFDLENBQUMsU0FBUyxDQUFBO1lBQ3BFLElBQ0UsT0FBTyxNQUFNLEtBQUssUUFBUTtnQkFDMUIsQ0FBQyxNQUFNLENBQUMsU0FBUyxDQUFDLE1BQU0sQ0FBQztnQkFDekIsTUFBTSxHQUFHLENBQUM7Z0JBQ1YsTUFBTSxHQUFHLEdBQUc7Z0JBRVosTUFBTSxJQUFJLGtCQUFRLENBQ2hCLDJEQUEyRCxDQUM1RCxDQUFBO1lBQ0gsTUFBTSxRQUFRLEdBQW9CO2dCQUNoQyxHQUFHLE1BQU07Z0JBQ1QsY0FBYyxFQUFFLE1BQU07Z0JBQ3RCLE9BQU8sRUFBRSxNQUFNLENBQUMsYUFBYSxJQUFJLE9BQU87Z0JBQ3hDLE1BQU0sRUFBRSxTQUFTLEtBQUssTUFBTSxDQUFDLENBQUMsQ0FBQyxLQUFLLENBQUMsQ0FBQyxDQUFDLE1BQU0sQ0FBQyxNQUFNLEtBQUssS0FBSzthQUMvRCxDQUFBO1lBQ0QsTUFBTSxRQUFRLEdBQUcsSUFBSSxpQkFBUSxDQUFDLFFBQVEsRUFBRSxXQUFXLENBQUMsQ0FBQTtZQUNwRCxNQUFNLFFBQVEsQ0FBQyxXQUFXLEVBQUUsQ0FBQTtZQUM1QixNQUFNLEdBQUcsR0FBRztnQkFDVixRQUFRO2dCQUNSLE1BQU0sRUFBRSxLQUFLLEVBQUUsT0FBaUQsRUFBRSxFQUFFO29CQUNsRSxJQUFJLENBQUM7d0JBQ0gsTUFBTSxRQUFRLENBQUMsYUFBYSxDQUFDLE9BQU8sQ0FBQyxDQUFBO29CQUN2QyxDQUFDO29CQUFDLE9BQU8sS0FBSyxFQUFFLENBQUM7d0JBQ2YsSUFDRSxLQUFLLFlBQVksNEJBQW1COzRCQUNwQyxLQUFLLFlBQVkscUJBQWM7NEJBRS9CLE1BQU0sS0FBSyxDQUFBO3dCQUNiLE1BQU0sSUFBSSxrQkFBUSxDQUNoQixxSEFBcUgsQ0FDdEgsQ0FBQTtvQkFDSCxDQUFDO2dCQUNILENBQUM7Z0JBQ0QsT0FBTyxFQUFFLEdBQUcsRUFBRSxDQUFDLElBQUEsaUJBQU8sRUFBQyxLQUFLLEVBQUUsTUFBTSxDQUFDO2dCQUNyQyxjQUFjLEVBQUUsT0FBTyxFQUFFLGNBQWM7Z0JBQ3ZDLFVBQVUsRUFBRSxPQUFPLEVBQUUsVUFBVTtnQkFDL0IsU0FBUyxFQUFFLFNBQVMsS0FBSyxXQUFXLElBQUksQ0FBQyxPQUFPLEVBQUUsY0FBYztnQkFDaEUsS0FBSyxFQUFFLHlCQUFVLENBQUMsSUFBSSxDQUNwQixJQUFJLEVBQ0osS0FBSyxFQUNMLE9BQU8sRUFBRSxjQUFjLElBQUksU0FBUyxDQUNyQztnQkFDRCxLQUFLLEVBQUUsb0JBQVUsQ0FBQyxJQUFJLENBQUMsSUFBSSxFQUFFLEtBQUssRUFBRSxRQUFRLENBQUM7Z0JBQzdDLFVBQVUsRUFBRSxPQUFPLENBQUMsVUFBVTtnQkFDOUIsSUFBSTthQUNMLENBQUE7WUFDRCxJQUFJLFlBQVksS0FBSyxTQUFTLElBQUksU0FBUyxLQUFLLE1BQU07Z0JBQ3BELE1BQU0sSUFBQSxzQkFBYSxFQUFDLEtBQUssRUFBRSxHQUFHLEVBQUUsWUFBWSxDQUFDLENBQUE7aUJBQzFDLElBQUksU0FBUyxLQUFLLE1BQU0sRUFBRSxDQUFDO2dCQUM5QixNQUFNLElBQUEsYUFBSSxFQUFDLEtBQUssRUFBRSxRQUFRLEVBQUUsR0FBRyxDQUFDLENBQUE7Z0JBQ2hDLE1BQU0sR0FBRyxDQUFDLE1BQU0sQ0FDZCxDQUFDLEtBQUssQ0FBQyxRQUFRLElBQUksRUFBRSxDQUFDLENBQUMsR0FBRyxDQUFDLENBQUMsR0FBRyxFQUFFLEVBQUUsQ0FBQyxDQUFDO29CQUNuQyxNQUFNLEVBQUUsQ0FBQyxHQUFHLENBQUMsR0FBRyxFQUFFLEdBQUcsQ0FBQyxLQUFLLEVBQUUsR0FBRyxDQUFDLEdBQUcsQ0FBQztvQkFDckMsT0FBTyxFQUFFLG1CQUFtQjtpQkFDN0IsQ0FBQyxDQUFDLENBQ0osQ0FBQTtZQUNILENBQUM7O2dCQUFNLE1BQU0sSUFBQSxhQUFJLEVBQUMsS0FBSyxFQUFFLFFBQVEsRUFBRSxHQUFHLENBQUMsQ0FBQTtRQUN6QyxDQUFDO1FBQUMsT0FBTyxLQUFLLEVBQUUsQ0FBQztZQUNmLEtBQUssQ0FBQyxTQUFTO2dCQUNiLEtBQUssWUFBWSxrQkFBUTtvQkFDekIsS0FBSyxZQUFZLDRCQUFtQjtvQkFDcEMsS0FBSyxZQUFZLHFCQUFjO29CQUM3QixDQUFDLENBQUMsS0FBSyxDQUFDLE9BQU87b0JBQ2YsQ0FBQyxDQUFDLGlFQUFpRSxDQUFBO1lBQ3ZFLE1BQU0sSUFBSSxDQUFDLEtBQUssRUFBRSxLQUFLLENBQUMsQ0FBQTtZQUN4QixJQUNFLEtBQUssWUFBWSw0QkFBbUI7Z0JBQ3BDLEtBQUssWUFBWSxxQkFBYztnQkFFL0IsTUFBTSxJQUFJLGtCQUFRLENBQUMsS0FBSyxDQUFDLE9BQU8sQ0FBQyxDQUFBO1lBQ25DLE1BQU0sS0FBSyxZQUFZLGtCQUFRLENBQUMsQ0FBQyxDQUFDLEtBQUssQ0FBQyxDQUFDLENBQUMsSUFBSSxLQUFLLENBQUMsS0FBSyxDQUFDLFNBQVMsQ0FBQyxDQUFBO1FBQ3RFLENBQUM7SUFDSCxDQUFDLENBQUMsQ0FBQTtBQUNKLENBQUMifQ==