"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = reconcile;
const service_1 = require("../sync/service");
async function reconcile(scope) {
    await (0, service_1.synchronize)(scope, "reconcile");
}
exports.config = {
    name: "google-sheets-sync-reconcile",
    schedule: "* * * * *",
};
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicmVjb25jaWxlLWdvb2dsZS1zaGVldC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9qb2JzL3JlY29uY2lsZS1nb29nbGUtc2hlZXQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBRUEsNEJBRUM7QUFIRCw2Q0FBNkM7QUFDOUIsS0FBSyxVQUFVLFNBQVMsQ0FBQyxLQUFzQjtJQUM1RCxNQUFNLElBQUEscUJBQVcsRUFBQyxLQUFLLEVBQUUsV0FBVyxDQUFDLENBQUE7QUFDdkMsQ0FBQztBQUNZLFFBQUEsTUFBTSxHQUFHO0lBQ3BCLElBQUksRUFBRSw4QkFBOEI7SUFDcEMsUUFBUSxFQUFFLFdBQVc7Q0FDdEIsQ0FBQSJ9