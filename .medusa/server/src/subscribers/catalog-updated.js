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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy11cGRhdGVkLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N1YnNjcmliZXJzL2NhdGFsb2ctdXBkYXRlZC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFRQSxpQ0FJQztBQVhELHFEQUlrQztBQUNsQywyREFBbUU7QUFFcEQsS0FBSyxVQUFVLGNBQWMsQ0FBQyxFQUMzQyxTQUFTLEdBQ3NCO0lBQy9CLE1BQU0sSUFBQSwyQ0FBMEIsRUFBQyxTQUFTLENBQUMsQ0FBQTtBQUM3QyxDQUFDO0FBRVksUUFBQSxNQUFNLEdBQXFCO0lBQ3RDLEtBQUssRUFBRTtRQUNMLDZCQUFxQixDQUFDLE9BQU87UUFDN0IsNkJBQXFCLENBQUMsT0FBTztRQUM3QixvQ0FBNEIsQ0FBQyxPQUFPO1FBQ3BDLG9DQUE0QixDQUFDLE9BQU87UUFDcEMscUJBQWEsQ0FBQyxhQUFhO0tBQzVCO0lBQ0QsT0FBTyxFQUFFLEVBQUUsWUFBWSxFQUFFLG9DQUFvQyxFQUFFO0NBQ2hFLENBQUEifQ==