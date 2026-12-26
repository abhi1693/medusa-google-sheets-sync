"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = reconcileCatalog;
const catalog_events_1 = require("../sync/catalog-events");
const service_1 = require("../sync/service");
async function reconcileCatalog({ container }) {
    await (0, service_1.synchronize)(container, "store-event");
}
exports.config = {
    event: catalog_events_1.catalogReconciliation,
    context: { subscriberId: "google-sheets-sync-reconcile-catalog" },
};
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmVjb25jaWxlLWNhdGFsb2cuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zdWJzY3JpYmVycy9yZWNvbmNpbGUtY2F0YWxvZy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7O0FBQ0EsMkRBQThEO0FBQzlELDZDQUE2QztBQUM5QixLQUFLLDJCQUEyQixFQUFFLFNBQVMsRUFBa0I7SUFDMUUsTUFBTSxJQUFBLHFCQUFXLEVBQUMsU0FBUyxFQUFFLGFBQWEsQ0FBQyxDQUFBO0FBQzdDLENBQUM7QUFDWSxRQUFBLE1BQU0sR0FBcUI7SUFDdEMsS0FBSyxFQUFFLHNDQUFxQjtJQUM1QixPQUFPLEVBQUUsRUFBRSxZQUFZLEVBQUUsc0NBQXNDLEVBQUU7Q0FDbEUsQ0FBQSJ9