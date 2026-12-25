"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SheetSyncState = void 0;
const utils_1 = require("@medusajs/framework/utils");
exports.SheetSyncState = utils_1.model.define("sheet_sync_state", {
    id: utils_1.model.text().primaryKey(),
    data: utils_1.model.json(),
});
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2hlZXQtc3luYy1zdGF0ZS5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vLi4vLi4vc3JjL21vZHVsZXMvZ29vZ2xlLXNoZWV0cy1zeW5jL21vZGVscy9zaGVldC1zeW5jLXN0YXRlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7OztBQUFBLHFEQUFpRDtBQUVwQyxRQUFBLGNBQWMsR0FBRyxhQUFLLENBQUMsTUFBTSxDQUFDLGtCQUFrQixFQUFFO0lBQzdELEVBQUUsRUFBRSxhQUFLLENBQUMsSUFBSSxFQUFFLENBQUMsVUFBVSxFQUFFO0lBQzdCLElBQUksRUFBRSxhQUFLLENBQUMsSUFBSSxFQUFFO0NBQ25CLENBQUMsQ0FBQSJ9