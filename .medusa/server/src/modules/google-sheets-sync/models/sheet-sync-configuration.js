"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SheetSyncConfiguration = void 0;
const utils_1 = require("@medusajs/framework/utils");
exports.SheetSyncConfiguration = utils_1.model.define("sheet_sync_configuration", {
    id: utils_1.model.text().primaryKey(),
    revision: utils_1.model.number(),
    data: utils_1.model.json(),
});
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2hlZXQtc3luYy1jb25maWd1cmF0aW9uLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vLi4vLi4vc3JjL21vZHVsZXMvZ29vZ2xlLXNoZWV0cy1zeW5jL21vZGVscy9zaGVldC1zeW5jLWNvbmZpZ3VyYXRpb24udHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBQUEscURBQWlEO0FBRXBDLFFBQUEsc0JBQXNCLEdBQUcsYUFBSyxDQUFDLE1BQU0sQ0FBQywwQkFBMEIsRUFBRTtJQUM3RSxFQUFFLEVBQUUsYUFBSyxDQUFDLElBQUksRUFBRSxDQUFDLFVBQVUsRUFBRTtJQUM3QixRQUFRLEVBQUUsYUFBSyxDQUFDLE1BQU0sRUFBRTtJQUN4QixJQUFJLEVBQUUsYUFBSyxDQUFDLElBQUksRUFBRTtDQUNuQixDQUFDLENBQUEifQ==