"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SheetSyncEdit = void 0;
const utils_1 = require("@medusajs/framework/utils");
exports.SheetSyncEdit = utils_1.model.define("sheet_sync_edit", {
    id: utils_1.model.id().primaryKey(),
    binding: utils_1.model.text().index(),
    data: utils_1.model.json(),
});
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2hlZXQtc3luYy1lZGl0LmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vLi4vLi4vc3JjL21vZHVsZXMvZ29vZ2xlLXNoZWV0cy1zeW5jL21vZGVscy9zaGVldC1zeW5jLWVkaXQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBQUEscURBQWlEO0FBQ3BDLFFBQUEsYUFBYSxHQUFHLGFBQUssQ0FBQyxNQUFNLENBQUMsaUJBQWlCLEVBQUU7SUFDM0QsRUFBRSxFQUFFLGFBQUssQ0FBQyxFQUFFLEVBQUUsQ0FBQyxVQUFVLEVBQUU7SUFDM0IsT0FBTyxFQUFFLGFBQUssQ0FBQyxJQUFJLEVBQUUsQ0FBQyxLQUFLLEVBQUU7SUFDN0IsSUFBSSxFQUFFLGFBQUssQ0FBQyxJQUFJLEVBQUU7Q0FDbkIsQ0FBQyxDQUFBIn0=