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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiaW52ZW50b3J5LWxldmVsLXVwZGF0ZWQuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zdWJzY3JpYmVycy9pbnZlbnRvcnktbGV2ZWwtdXBkYXRlZC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7O0FBQ0EscURBR2tDO0FBQ2xDLDJEQUFtRTtBQUVwRCxLQUFLLGdDQUFnQyxFQUNsRCxTQUFTLEdBQ3NCO0lBQy9CLE1BQU0sSUFBQSwyQ0FBMEIsRUFBQyxTQUFTLENBQUMsQ0FBQTtBQUM3QyxDQUFDO0FBRVksUUFBQSxNQUFNLEdBQXFCO0lBQ3RDLEtBQUssRUFBRTtRQUNMLHVCQUFlLENBQUMsdUJBQXVCO1FBQ3ZDLG9DQUE0QixDQUFDLE9BQU87S0FDckM7SUFDRCxPQUFPLEVBQUUsRUFBRSxZQUFZLEVBQUUsNENBQTRDLEVBQUU7Q0FDeEUsQ0FBQSJ9