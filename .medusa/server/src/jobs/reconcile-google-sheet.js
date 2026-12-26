"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = reconcile;
const service_1 = require("../sync/service");
async function reconcile(scope) {
    // Medusa runs jobs in a workflow step. Its service proxies wrap constructor
    // and replace transaction contexts. Use the registered services in a child
    // scope so the sync can open and verify its own per-field transactions.
    const sync = scope.createScope();
    try {
        await (0, service_1.synchronize)(sync, "reconcile");
    }
    finally {
        await sync.dispose();
    }
}
exports.config = {
    name: "google-sheets-sync-reconcile",
    schedule: "* * * * *",
};
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmVjb25jaWxlLWdvb2dsZS1zaGVldC5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL2pvYnMvcmVjb25jaWxlLWdvb2dsZS1zaGVldC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7O0FBQ0EsNkNBQTZDO0FBQzlCLEtBQUssb0JBQW9CLEtBQXNCO0lBQzVELDRFQUE0RTtJQUM1RSwyRUFBMkU7SUFDM0Usd0VBQXdFO0lBQ3hFLE1BQU0sSUFBSSxHQUFHLEtBQUssQ0FBQyxXQUFXLEVBQUUsQ0FBQTtJQUNoQyxJQUFJLENBQUM7UUFDSCxNQUFNLElBQUEscUJBQVcsRUFBQyxJQUFJLEVBQUUsV0FBVyxDQUFDLENBQUE7SUFDdEMsQ0FBQztZQUFTLENBQUM7UUFDVCxNQUFNLElBQUksQ0FBQyxPQUFPLEVBQUUsQ0FBQTtJQUN0QixDQUFDO0FBQ0gsQ0FBQztBQUNZLFFBQUEsTUFBTSxHQUFHO0lBQ3BCLElBQUksRUFBRSw4QkFBOEI7SUFDcEMsUUFBUSxFQUFFLFdBQVc7Q0FDdEIsQ0FBQSJ9