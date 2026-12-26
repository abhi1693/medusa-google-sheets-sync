"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SheetSyncConfiguration = void 0;
const utils_1 = require("@medusajs/framework/utils");
exports.SheetSyncConfiguration = utils_1.model.define("sheet_sync_configuration", {
    id: utils_1.model.text().primaryKey(),
    revision: utils_1.model.number(),
    data: utils_1.model.json(),
});
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2hlZXQtc3luYy1jb25maWd1cmF0aW9uLmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi8uLi8uLi9zcmMvbW9kdWxlcy9nb29nbGUtc2hlZXRzLXN5bmMvbW9kZWxzL3NoZWV0LXN5bmMtY29uZmlndXJhdGlvbi50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSxxREFBaUQ7QUFFcEMsUUFBQSxzQkFBc0IsR0FBRyxhQUFLLENBQUMsTUFBTSxDQUFDLDBCQUEwQixFQUFFO0lBQzdFLEVBQUUsRUFBRSxhQUFLLENBQUMsSUFBSSxFQUFFLENBQUMsVUFBVSxFQUFFO0lBQzdCLFFBQVEsRUFBRSxhQUFLLENBQUMsTUFBTSxFQUFFO0lBQ3hCLElBQUksRUFBRSxhQUFLLENBQUMsSUFBSSxFQUFFO0NBQ25CLENBQUMsQ0FBQSJ9