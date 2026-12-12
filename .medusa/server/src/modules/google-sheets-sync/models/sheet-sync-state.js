"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SheetSyncState = void 0;
const utils_1 = require("@medusajs/framework/utils");
exports.SheetSyncState = utils_1.model.define("sheet_sync_state", {
    id: utils_1.model.text().primaryKey(),
    data: utils_1.model.json(),
});
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2hlZXQtc3luYy1zdGF0ZS5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uLy4uLy4uL3NyYy9tb2R1bGVzL2dvb2dsZS1zaGVldHMtc3luYy9tb2RlbHMvc2hlZXQtc3luYy1zdGF0ZS50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSxxREFBaUQ7QUFFcEMsUUFBQSxjQUFjLEdBQUcsYUFBSyxDQUFDLE1BQU0sQ0FBQyxrQkFBa0IsRUFBRTtJQUM3RCxFQUFFLEVBQUUsYUFBSyxDQUFDLElBQUksRUFBRSxDQUFDLFVBQVUsRUFBRTtJQUM3QixJQUFJLEVBQUUsYUFBSyxDQUFDLElBQUksRUFBRTtDQUNuQixDQUFDLENBQUEifQ==