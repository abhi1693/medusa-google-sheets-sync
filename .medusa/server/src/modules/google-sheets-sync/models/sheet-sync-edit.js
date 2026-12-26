"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SheetSyncEdit = void 0;
const utils_1 = require("@medusajs/framework/utils");
exports.SheetSyncEdit = utils_1.model.define("sheet_sync_edit", {
    id: utils_1.model.id().primaryKey(),
    binding: utils_1.model.text().index(),
    data: utils_1.model.json(),
});
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2hlZXQtc3luYy1lZGl0LmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi9zcmMvbW9kdWxlcy9nb29nbGUtc2hlZXRzLXN5bmMvbW9kZWxzL3NoZWV0LXN5bmMtZWRpdC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSxxREFBaUQ7QUFDcEMsUUFBQSxhQUFhLEdBQUcsYUFBSyxDQUFDLE1BQU0sQ0FBQyxpQkFBaUIsRUFBRTtJQUMzRCxFQUFFLEVBQUUsYUFBSyxDQUFDLEVBQUUsRUFBRSxDQUFDLFVBQVUsRUFBRTtJQUMzQixPQUFPLEVBQUUsYUFBSyxDQUFDLElBQUksRUFBRSxDQUFDLEtBQUssRUFBRTtJQUM3QixJQUFJLEVBQUUsYUFBSyxDQUFDLElBQUksRUFBRTtDQUNuQixDQUFDLENBQUEifQ==