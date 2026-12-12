"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.config = void 0;
exports.default = edited;
const service_1 = require("../sync/service");
async function edited({ container, }) {
    await (0, service_1.synchronize)(container, "reconcile");
}
exports.config = { event: "google-sheets-sync.edited" };
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ29vZ2xlLXNoZWV0LWVkaXRlZC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zdWJzY3JpYmVycy9nb29nbGUtc2hlZXQtZWRpdGVkLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUVBLHlCQUlDO0FBTEQsNkNBQTZDO0FBQzlCLEtBQUssVUFBVSxNQUFNLENBQUMsRUFDbkMsU0FBUyxHQUNzQjtJQUMvQixNQUFNLElBQUEscUJBQVcsRUFBQyxTQUFTLEVBQUUsV0FBVyxDQUFDLENBQUE7QUFDM0MsQ0FBQztBQUNZLFFBQUEsTUFBTSxHQUFxQixFQUFFLEtBQUssRUFBRSwyQkFBMkIsRUFBRSxDQUFBIn0=