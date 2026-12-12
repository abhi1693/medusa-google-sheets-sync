"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.moduleFor = void 0;
exports.status = status;
exports.adminStatus = adminStatus;
exports.synchronize = synchronize;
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
async function synchronize(scope, direction, level, cancelExport) {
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2VydmljZS5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3NlcnZpY2UudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBcUJBLHdCQWtCQztBQUNELGtDQU9DO0FBRUQsa0NBc0lDO0FBdkxELGlDQUF1QztBQU92QyxxREFBbUQ7QUFFbkQsdUNBQXlEO0FBQ3pELHVDQUF1QztBQUN2QyxxQ0FBb0Q7QUFDcEQscUNBQXdEO0FBQ3hELG1DQUE0RTtBQUU1RSx5Q0FBdUQ7QUFDdkQsdUNBQXNDO0FBQTdCLHFHQUFBLFNBQVMsT0FBQTtBQUNsQixLQUFLLFVBQVUsSUFBSSxDQUFDLE9BQXlCLEVBQUUsRUFBVTtJQUN2RCxNQUFNLENBQUMsTUFBTSxDQUFDLEdBQUcsTUFBTSxPQUFPLENBQUMsbUJBQW1CLENBQUMsRUFBRSxFQUFFLEVBQUUsQ0FBQyxDQUFBO0lBQzFELE9BQU8sTUFBTSxDQUFDLENBQUMsQ0FBRSxNQUFNLENBQUMsSUFBNkIsQ0FBQyxDQUFDLENBQUMsSUFBQSxvQkFBWSxHQUFFLENBQUE7QUFDeEUsQ0FBQztBQUNNLEtBQUssVUFBVSxNQUFNLENBQUMsS0FBc0I7SUFDakQsTUFBTSxFQUFFLE9BQU8sRUFBRSxNQUFNLEVBQUUsRUFBRSxFQUFFLFdBQVcsRUFBRSxHQUFHLE1BQU0sSUFBQSxrQkFBTyxFQUFDLEtBQUssQ0FBQyxDQUFBO0lBQ2pFLE1BQU0sS0FBSyxHQUFHLE1BQU0sSUFBSSxDQUFDLE9BQU8sRUFBRSxFQUFFLENBQUMsQ0FBQTtJQUNyQyxPQUFPO1FBQ0wsVUFBVSxFQUFFLENBQUMsQ0FBQyxXQUFXLElBQUksQ0FBQyxDQUFDLE1BQU0sQ0FBQyxhQUFhLElBQUksQ0FBQyxDQUFDLE1BQU0sQ0FBQyxVQUFVO1FBQzFFLFNBQVMsRUFBRSxNQUFNLENBQUMsU0FBUztRQUMzQixXQUFXLEVBQUUsQ0FBQyxDQUFDLEtBQUssQ0FBQyxRQUFRO1FBQzdCLE1BQU0sRUFBRSxNQUFNLENBQUMsTUFBTSxLQUFLLEtBQUs7UUFDL0IsVUFBVSxFQUFFLE1BQU0sQ0FBQyxVQUFVO1FBQzdCLElBQUksRUFBRSxLQUFLLENBQUMsUUFBUSxFQUFFLE1BQU0sSUFBSSxDQUFDO1FBQ2pDLFFBQVEsRUFBRSxLQUFLLENBQUMsUUFBUTtRQUN4QixRQUFRLEVBQUUsS0FBSyxDQUFDLFFBQVE7UUFDeEIsYUFBYSxFQUFFLEtBQUssQ0FBQyxVQUFVLEVBQUUsV0FBVyxJQUFJLElBQUk7UUFDcEQsU0FBUyxFQUFFLEtBQUssQ0FBQyxTQUFTO1FBQzFCLE1BQU0sRUFBRSxLQUFLLENBQUMsTUFBTTtRQUNwQixNQUFNLEVBQUUsS0FBSyxDQUFDLE1BQU07UUFDcEIsTUFBTSxFQUFFLEtBQUssQ0FBQyxNQUFNO0tBQ3JCLENBQUE7QUFDSCxDQUFDO0FBQ00sS0FBSyxVQUFVLFdBQVcsQ0FBQyxHQUErQjtJQUMvRCxNQUFNLEVBQUUsU0FBUyxFQUFFLEdBQUcsSUFBQSxvQkFBUyxFQUFDLEdBQUcsQ0FBQyxLQUFLLENBQUMsQ0FBQyxNQUFNLENBQUE7SUFDakQsT0FBTztRQUNMLEdBQUcsQ0FBQyxNQUFNLE1BQU0sQ0FBQyxHQUFHLENBQUMsS0FBSyxDQUFDLENBQUM7UUFDNUIsT0FBTyxFQUFFLE1BQU0sU0FBUyxDQUFDLEdBQUcsRUFBRSxNQUFNLENBQUM7UUFDckMsT0FBTyxFQUFFLE1BQU0sU0FBUyxDQUFDLEdBQUcsRUFBRSxNQUFNLENBQUM7S0FDdEMsQ0FBQTtBQUNILENBQUM7QUFFTSxLQUFLLFVBQVUsV0FBVyxDQUMvQixLQUFzQixFQUN0QixTQUF3RCxFQUN4RCxLQUFtQyxFQUNuQyxZQUFxQjtJQUVyQixPQUFPLElBQUEsaUJBQU0sRUFBQyxLQUFLLEVBQUUsS0FBSyxJQUFJLEVBQUU7UUFDOUIsTUFBTSxFQUFFLE9BQU8sRUFBRSxNQUFNLEVBQUUsRUFBRSxFQUFFLFdBQVcsRUFBRSxHQUFHLE1BQU0sSUFBQSxrQkFBTyxFQUFDLEtBQUssQ0FBQyxDQUFBO1FBQ2pFLE1BQU0sU0FBUyxHQUFHLFNBQVMsS0FBSyxXQUFXLElBQUksU0FBUyxLQUFLLGFBQWEsQ0FBQTtRQUMxRSxJQUNFLFNBQVM7WUFDVCxDQUFDLENBQUMsTUFBTSxDQUFDLFNBQVMsSUFBSSxDQUFDLFNBQVMsS0FBSyxhQUFhLElBQUksQ0FBQyxNQUFNLENBQUMsTUFBTSxDQUFDLENBQUM7WUFFdEUsT0FBTTtRQUNSLElBQUksQ0FBQyxXQUFXLElBQUksQ0FBQyxNQUFNLENBQUMsYUFBYSxJQUFJLENBQUMsTUFBTSxDQUFDLFVBQVUsRUFBRSxDQUFDO1lBQ2hFLElBQUksU0FBUztnQkFBRSxPQUFNO1lBQ3JCLE1BQU0sSUFBSSxrQkFBUSxDQUNoQixxRkFBcUYsQ0FDdEYsQ0FBQTtRQUNILENBQUM7UUFDRCxNQUFNLENBQUMsTUFBTSxDQUFDLEdBQUcsTUFBTSxPQUFPLENBQUMsbUJBQW1CLENBQUMsRUFBRSxFQUFFLEVBQUUsQ0FBQyxDQUFBO1FBQzFELElBQUksU0FBUyxHQUFHLENBQUMsQ0FBQyxNQUFNLENBQUE7UUFDeEIsTUFBTSxLQUFLLEdBQUcsTUFBTTtZQUNsQixDQUFDLENBQUUsTUFBTSxDQUFDLElBQTZCO1lBQ3ZDLENBQUMsQ0FBQyxJQUFBLG9CQUFZLEdBQUUsQ0FBQTtRQUNsQixJQUNFLEtBQUs7WUFDTCxDQUFDLEtBQUssQ0FBQyxTQUFTO1lBQ2hCLENBQUMsS0FBSyxDQUFDLFFBQVEsRUFBRSxJQUFJLENBQ25CLENBQUMsR0FBRyxFQUFFLEVBQUUsQ0FBQyxHQUFHLENBQUMsT0FBTyxLQUFLLEtBQUssQ0FBQyxFQUFFLElBQUksR0FBRyxDQUFDLEdBQUcsS0FBSyxLQUFLLENBQUMsR0FBRyxDQUMzRDtZQUVELE9BQU07UUFDUixNQUFNLE9BQU8sR0FBRyxNQUFNLElBQUEscUJBQVcsRUFBQyxPQUFPLEVBQUUsRUFBRSxFQUFFLEtBQUssQ0FBQyxDQUFBO1FBQ3JELE1BQU0sSUFBSSxHQUFHLEtBQUssRUFBRSxLQUFnQixFQUFFLElBQUksR0FBRyxJQUFJLEVBQUUsRUFBRTtZQUNuRCxNQUFNLE9BQU8sQ0FBQyxpQkFBaUIsQ0FDN0IsRUFBRSxFQUNGLEtBQUssRUFDTCxTQUFTLEVBQ1QsSUFBSSxDQUFDLENBQUMsQ0FBQyxDQUFDLEdBQUcsT0FBTyxDQUFDLEdBQUcsQ0FBQyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQzdCLENBQUE7WUFDRCxTQUFTLEdBQUcsSUFBSSxDQUFBO1lBQ2hCLElBQUksSUFBSTtnQkFBRSxPQUFPLENBQUMsR0FBRyxDQUFDLEtBQUssRUFBRSxDQUFBO1FBQy9CLENBQUMsQ0FBQTtRQUNELElBQUksU0FBUyxLQUFLLE1BQU0sSUFBSSxDQUFDLEtBQUssQ0FBQyxRQUFRLElBQUksQ0FBQyxLQUFLLENBQUMsVUFBVSxFQUFFLENBQUM7WUFDakUsSUFBSSxTQUFTLEtBQUssTUFBTTtnQkFDdEIsTUFBTSxJQUFJLGtCQUFRLENBQ2hCLHFEQUFxRCxDQUN0RCxDQUFBO1lBQ0gsT0FBTTtRQUNSLENBQUM7UUFDRCxJQUFJLENBQUM7WUFDSCxJQUFJLE9BQU8sR0FBRyxLQUFLLENBQUMsT0FBTyxDQUFBO1lBQzNCLElBQUksQ0FBQyxPQUFPLEVBQUUsQ0FBQztnQkFDYixNQUFNLFFBQVEsR0FBRyxNQUFNLEtBQUs7cUJBQ3pCLE9BQU8sQ0FBd0IsZUFBTyxDQUFDLGNBQWMsQ0FBQztxQkFDdEQscUJBQXFCLENBQUMsTUFBTSxDQUFDLFVBQVUsQ0FBQyxDQUFBO2dCQUMzQyxPQUFPLEdBQUc7b0JBQ1IsS0FBSztvQkFDTCxTQUFTLEdBQUcsTUFBTSxDQUFDLFlBQVksQ0FBQyxXQUFXLEVBQUUsR0FBRyxHQUFHO29CQUNuRCxRQUFRLENBQUMsSUFBSSxHQUFHLFFBQVE7aUJBQ3pCLENBQUE7WUFDSCxDQUFDO1lBQ0QsS0FBSyxDQUFDLE9BQU8sR0FBRyxPQUFPLENBQUE7WUFDdkIsTUFBTSxRQUFRLEdBQUcsTUFBTSxLQUFLO2lCQUN6QixPQUFPLENBQXlCLGVBQU8sQ0FBQyxRQUFRLENBQUM7aUJBQ2pELGdCQUFnQixDQUFDLE1BQU0sQ0FBQyxZQUFZLENBQUMsQ0FBQTtZQUN4QyxNQUFNLE1BQU0sR0FDVixnQkFBZ0IsSUFBSSxRQUFRLENBQUMsQ0FBQyxDQUFDLFFBQVEsQ0FBQyxjQUFjLENBQUMsQ0FBQyxDQUFDLFNBQVMsQ0FBQTtZQUNwRSxJQUNFLE9BQU8sTUFBTSxLQUFLLFFBQVE7Z0JBQzFCLENBQUMsTUFBTSxDQUFDLFNBQVMsQ0FBQyxNQUFNLENBQUM7Z0JBQ3pCLE1BQU0sR0FBRyxDQUFDO2dCQUNWLE1BQU0sR0FBRyxHQUFHO2dCQUVaLE1BQU0sSUFBSSxrQkFBUSxDQUNoQiwyREFBMkQsQ0FDNUQsQ0FBQTtZQUNILE1BQU0sUUFBUSxHQUFvQjtnQkFDaEMsR0FBRyxNQUFNO2dCQUNULGNBQWMsRUFBRSxNQUFNO2dCQUN0QixPQUFPLEVBQUUsTUFBTSxDQUFDLGFBQWEsSUFBSSxPQUFPO2dCQUN4QyxNQUFNLEVBQUUsU0FBUyxLQUFLLE1BQU0sQ0FBQyxDQUFDLENBQUMsS0FBSyxDQUFDLENBQUMsQ0FBQyxNQUFNLENBQUMsTUFBTSxLQUFLLEtBQUs7YUFDL0QsQ0FBQTtZQUNELE1BQU0sUUFBUSxHQUFHLElBQUksaUJBQVEsQ0FBQyxRQUFRLEVBQUUsV0FBVyxDQUFDLENBQUE7WUFDcEQsTUFBTSxRQUFRLENBQUMsV0FBVyxFQUFFLENBQUE7WUFDNUIsTUFBTSxHQUFHLEdBQUc7Z0JBQ1YsUUFBUTtnQkFDUixNQUFNLEVBQUUsS0FBSyxFQUFFLE9BQWlELEVBQUUsRUFBRTtvQkFDbEUsSUFBSSxDQUFDO3dCQUNILE1BQU0sUUFBUSxDQUFDLGFBQWEsQ0FBQyxPQUFPLENBQUMsQ0FBQTtvQkFDdkMsQ0FBQztvQkFBQyxPQUFPLEtBQUssRUFBRSxDQUFDO3dCQUNmLElBQ0UsS0FBSyxZQUFZLDRCQUFtQjs0QkFDcEMsS0FBSyxZQUFZLHFCQUFjOzRCQUUvQixNQUFNLEtBQUssQ0FBQTt3QkFDYixNQUFNLElBQUksa0JBQVEsQ0FDaEIscUhBQXFILENBQ3RILENBQUE7b0JBQ0gsQ0FBQztnQkFDSCxDQUFDO2dCQUNELE9BQU8sRUFBRSxHQUFHLEVBQUUsQ0FBQyxJQUFBLGlCQUFPLEVBQUMsS0FBSyxFQUFFLE1BQU0sQ0FBQztnQkFDckMsS0FBSyxFQUFFLG9CQUFVLENBQUMsSUFBSSxDQUFDLElBQUksRUFBRSxLQUFLLEVBQUUsUUFBUSxDQUFDO2dCQUM3QyxVQUFVLEVBQUUsT0FBTyxDQUFDLFVBQVU7Z0JBQzlCLElBQUk7YUFDTCxDQUFBO1lBQ0QsSUFBSSxZQUFZLEtBQUssU0FBUyxJQUFJLFNBQVMsS0FBSyxNQUFNO2dCQUNwRCxNQUFNLElBQUEsc0JBQWEsRUFBQyxLQUFLLEVBQUUsR0FBRyxFQUFFLFlBQVksQ0FBQyxDQUFBO2lCQUMxQyxJQUFJLFNBQVMsS0FBSyxNQUFNLEVBQUUsQ0FBQztnQkFDOUIsTUFBTSxJQUFBLGFBQUksRUFBQyxLQUFLLEVBQUUsUUFBUSxFQUFFLEdBQUcsQ0FBQyxDQUFBO2dCQUNoQyxNQUFNLEdBQUcsQ0FBQyxNQUFNLENBQ2QsQ0FBQyxLQUFLLENBQUMsUUFBUSxJQUFJLEVBQUUsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxDQUFDLEdBQUcsRUFBRSxFQUFFLENBQUMsQ0FBQztvQkFDbkMsTUFBTSxFQUFFLENBQUMsR0FBRyxDQUFDLEdBQUcsRUFBRSxHQUFHLENBQUMsS0FBSyxFQUFFLEdBQUcsQ0FBQyxHQUFHLENBQUM7b0JBQ3JDLE9BQU8sRUFBRSxtQkFBbUI7aUJBQzdCLENBQUMsQ0FBQyxDQUNKLENBQUE7WUFDSCxDQUFDOztnQkFBTSxNQUFNLElBQUEsYUFBSSxFQUFDLEtBQUssRUFBRSxRQUFRLEVBQUUsR0FBRyxDQUFDLENBQUE7UUFDekMsQ0FBQztRQUFDLE9BQU8sS0FBSyxFQUFFLENBQUM7WUFDZixLQUFLLENBQUMsU0FBUztnQkFDYixLQUFLLFlBQVksa0JBQVE7b0JBQ3pCLEtBQUssWUFBWSw0QkFBbUI7b0JBQ3BDLEtBQUssWUFBWSxxQkFBYztvQkFDN0IsQ0FBQyxDQUFDLEtBQUssQ0FBQyxPQUFPO29CQUNmLENBQUMsQ0FBQyxpRUFBaUUsQ0FBQTtZQUN2RSxNQUFNLElBQUksQ0FBQyxLQUFLLEVBQUUsS0FBSyxDQUFDLENBQUE7WUFDeEIsSUFDRSxLQUFLLFlBQVksNEJBQW1CO2dCQUNwQyxLQUFLLFlBQVkscUJBQWM7Z0JBRS9CLE1BQU0sSUFBSSxrQkFBUSxDQUFDLEtBQUssQ0FBQyxPQUFPLENBQUMsQ0FBQTtZQUNuQyxNQUFNLEtBQUssWUFBWSxrQkFBUSxDQUFDLENBQUMsQ0FBQyxLQUFLLENBQUMsQ0FBQyxDQUFDLElBQUksS0FBSyxDQUFDLEtBQUssQ0FBQyxTQUFTLENBQUMsQ0FBQTtRQUN0RSxDQUFDO0lBQ0gsQ0FBQyxDQUFDLENBQUE7QUFDSixDQUFDIn0=