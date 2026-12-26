"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = catalogUpdated;
const utils_1 = require("@medusajs/framework/utils");
const catalog_events_1 = require("../sync/catalog-events");
async function catalogUpdated({ container, }) {
    await (0, catalog_events_1.queueCatalogReconciliation)(container);
}
exports.config = {
    event: [
        utils_1.ProductWorkflowEvents.CREATED,
        utils_1.ProductWorkflowEvents.UPDATED,
        utils_1.ProductVariantWorkflowEvents.CREATED,
        utils_1.ProductVariantWorkflowEvents.UPDATED,
        utils_1.PricingEvents.PRICE_UPDATED,
    ],
    context: { subscriberId: "google-sheets-sync-catalog-updated" },
};
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy11cGRhdGVkLmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3Vic2NyaWJlcnMvY2F0YWxvZy11cGRhdGVkLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7QUFDQSxxREFJa0M7QUFDbEMsMkRBQW1FO0FBRXBELEtBQUsseUJBQXlCLEVBQzNDLFNBQVMsR0FDc0I7SUFDL0IsTUFBTSxJQUFBLDJDQUEwQixFQUFDLFNBQVMsQ0FBQyxDQUFBO0FBQzdDLENBQUM7QUFFWSxRQUFBLE1BQU0sR0FBcUI7SUFDdEMsS0FBSyxFQUFFO1FBQ0wsNkJBQXFCLENBQUMsT0FBTztRQUM3Qiw2QkFBcUIsQ0FBQyxPQUFPO1FBQzdCLG9DQUE0QixDQUFDLE9BQU87UUFDcEMsb0NBQTRCLENBQUMsT0FBTztRQUNwQyxxQkFBYSxDQUFDLGFBQWE7S0FDNUI7SUFDRCxPQUFPLEVBQUUsRUFBRSxZQUFZLEVBQUUsb0NBQW9DLEVBQUU7Q0FDaEUsQ0FBQSJ9