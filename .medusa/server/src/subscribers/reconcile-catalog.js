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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmVjb25jaWxlLWNhdGFsb2cuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3Vic2NyaWJlcnMvcmVjb25jaWxlLWNhdGFsb2cudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBR0EsbUNBRUM7QUFKRCwyREFBOEQ7QUFDOUQsNkNBQTZDO0FBQzlCLEtBQUssVUFBVSxnQkFBZ0IsQ0FBQyxFQUFFLFNBQVMsRUFBa0I7SUFDMUUsTUFBTSxJQUFBLHFCQUFXLEVBQUMsU0FBUyxFQUFFLGFBQWEsQ0FBQyxDQUFBO0FBQzdDLENBQUM7QUFDWSxRQUFBLE1BQU0sR0FBcUI7SUFDdEMsS0FBSyxFQUFFLHNDQUFxQjtJQUM1QixPQUFPLEVBQUUsRUFBRSxZQUFZLEVBQUUsc0NBQXNDLEVBQUU7Q0FDbEUsQ0FBQSJ9