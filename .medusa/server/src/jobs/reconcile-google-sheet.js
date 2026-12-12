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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmVjb25jaWxlLWdvb2dsZS1zaGVldC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9qb2JzL3JlY29uY2lsZS1nb29nbGUtc2hlZXQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBRUEsNEJBVUM7QUFYRCw2Q0FBNkM7QUFDOUIsS0FBSyxVQUFVLFNBQVMsQ0FBQyxLQUFzQjtJQUM1RCw0RUFBNEU7SUFDNUUsMkVBQTJFO0lBQzNFLHdFQUF3RTtJQUN4RSxNQUFNLElBQUksR0FBRyxLQUFLLENBQUMsV0FBVyxFQUFFLENBQUE7SUFDaEMsSUFBSSxDQUFDO1FBQ0gsTUFBTSxJQUFBLHFCQUFXLEVBQUMsSUFBSSxFQUFFLFdBQVcsQ0FBQyxDQUFBO0lBQ3RDLENBQUM7WUFBUyxDQUFDO1FBQ1QsTUFBTSxJQUFJLENBQUMsT0FBTyxFQUFFLENBQUE7SUFDdEIsQ0FBQztBQUNILENBQUM7QUFDWSxRQUFBLE1BQU0sR0FBRztJQUNwQixJQUFJLEVBQUUsOEJBQThCO0lBQ3BDLFFBQVEsRUFBRSxXQUFXO0NBQ3RCLENBQUEifQ==