"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = inventoryLevelUpdated;
const utils_1 = require("@medusajs/framework/utils");
const catalog_events_1 = require("../sync/catalog-events");
async function inventoryLevelUpdated({ container, }) {
    await (0, catalog_events_1.queueCatalogReconciliation)(container);
}
exports.config = {
    event: [
        utils_1.InventoryEvents.INVENTORY_LEVEL_UPDATED,
        utils_1.InventoryLevelWorkflowEvents.UPDATED,
    ],
    context: { subscriberId: "google-sheets-sync-inventory-level-updated" },
};
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiaW52ZW50b3J5LWxldmVsLXVwZGF0ZWQuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3Vic2NyaWJlcnMvaW52ZW50b3J5LWxldmVsLXVwZGF0ZWQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBT0Esd0NBSUM7QUFWRCxxREFHa0M7QUFDbEMsMkRBQW1FO0FBRXBELEtBQUssVUFBVSxxQkFBcUIsQ0FBQyxFQUNsRCxTQUFTLEdBQ3NCO0lBQy9CLE1BQU0sSUFBQSwyQ0FBMEIsRUFBQyxTQUFTLENBQUMsQ0FBQTtBQUM3QyxDQUFDO0FBRVksUUFBQSxNQUFNLEdBQXFCO0lBQ3RDLEtBQUssRUFBRTtRQUNMLHVCQUFlLENBQUMsdUJBQXVCO1FBQ3ZDLG9DQUE0QixDQUFDLE9BQU87S0FDckM7SUFDRCxPQUFPLEVBQUUsRUFBRSxZQUFZLEVBQUUsNENBQTRDLEVBQUU7Q0FDeEUsQ0FBQSJ9