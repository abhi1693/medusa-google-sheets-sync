"use strict";
var __decorate = (this && this.__decorate) || function (decorators, target, key, desc) {
    var c = arguments.length, r = c < 3 ? target : desc === null ? desc = Object.getOwnPropertyDescriptor(target, key) : desc, d;
    if (typeof Reflect === "object" && typeof Reflect.decorate === "function") r = Reflect.decorate(decorators, target, key, desc);
    else for (var i = decorators.length - 1; i >= 0; i--) if (d = decorators[i]) r = (c < 3 ? d(r) : c > 3 ? d(target, key, r) : d(target, key)) || r;
    return c > 3 && r && Object.defineProperty(target, key, r), r;
};
var __metadata = (this && this.__metadata) || function (k, v) {
    if (typeof Reflect === "object" && typeof Reflect.metadata === "function") return Reflect.metadata(k, v);
};
var __param = (this && this.__param) || function (paramIndex, decorator) {
    return function (target, key) { decorator(target, key, paramIndex); }
};
Object.defineProperty(exports, "__esModule", { value: true });
const utils_1 = require("@medusajs/framework/utils");
const sheet_sync_configuration_1 = require("./models/sheet-sync-configuration");
const sheet_sync_state_1 = require("./models/sheet-sync-state");
const sheet_sync_edit_1 = require("./models/sheet-sync-edit");
class SheetSyncService extends (0, utils_1.MedusaService)({
    SheetSyncEdit: sheet_sync_edit_1.SheetSyncEdit,
    SheetSyncState: sheet_sync_state_1.SheetSyncState,
    SheetSyncConfiguration: sheet_sync_configuration_1.SheetSyncConfiguration,
}) {
    config;
    constructor(container, options) {
        super(container);
        this.config = options;
    }
    async checkpointBinding(id, state, exists, receipts, context = {}) {
        const record = { id, data: { ...state } };
        if (exists)
            await this.updateSheetSyncStates(record, context);
        else
            await this.createSheetSyncStates(record, context);
        if (receipts.length)
            await this.deleteSheetSyncEdits(receipts, context);
    }
}
exports.default = SheetSyncService;
__decorate([
    (0, utils_1.InjectTransactionManager)(),
    __param(4, (0, utils_1.MedusaContext)()),
    __metadata("design:type", Function),
    __metadata("design:paramtypes", [String, Object, Boolean, Array, Object]),
    __metadata("design:returntype", Promise)
], SheetSyncService.prototype, "checkpointBinding", null);
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2VydmljZS5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uLy4uL3NyYy9tb2R1bGVzL2dvb2dsZS1zaGVldHMtc3luYy9zZXJ2aWNlLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7Ozs7Ozs7Ozs7O0FBQ0EscURBSWtDO0FBQ2xDLGdGQUEwRTtBQUMxRSxnRUFBMEQ7QUFHMUQsOERBQXdEO0FBRXhELE1BQXFCLGdCQUFpQixTQUFRLElBQUEscUJBQWEsRUFBQztJQUMxRCxhQUFhLEVBQWIsK0JBQWE7SUFDYixjQUFjLEVBQWQsaUNBQWM7SUFDZCxzQkFBc0IsRUFBdEIsaURBQXNCO0NBQ3ZCLENBQUM7SUFDUyxNQUFNLENBQWE7SUFDNUIsWUFBWSxTQUFrQyxFQUFFLE9BQW9CO1FBQ2xFLEtBQUssQ0FBQyxTQUFTLENBQUMsQ0FBQTtRQUNoQixJQUFJLENBQUMsTUFBTSxHQUFHLE9BQU8sQ0FBQTtJQUN2QixDQUFDO0lBR0ssQUFBTixLQUFLLENBQUMsaUJBQWlCLENBQ3JCLEVBQVUsRUFDVixLQUFnQixFQUNoQixNQUFlLEVBQ2YsUUFBa0IsRUFDRCxVQUFtQixFQUFFO1FBRXRDLE1BQU0sTUFBTSxHQUFHLEVBQUUsRUFBRSxFQUFFLElBQUksRUFBRSxFQUFFLEdBQUcsS0FBSyxFQUFFLEVBQUUsQ0FBQTtRQUN6QyxJQUFJLE1BQU07WUFBRSxNQUFNLElBQUksQ0FBQyxxQkFBcUIsQ0FBQyxNQUFNLEVBQUUsT0FBTyxDQUFDLENBQUE7O1lBQ3hELE1BQU0sSUFBSSxDQUFDLHFCQUFxQixDQUFDLE1BQU0sRUFBRSxPQUFPLENBQUMsQ0FBQTtRQUN0RCxJQUFJLFFBQVEsQ0FBQyxNQUFNO1lBQUUsTUFBTSxJQUFJLENBQUMsb0JBQW9CLENBQUMsUUFBUSxFQUFFLE9BQU8sQ0FBQyxDQUFBO0lBQ3pFLENBQUM7Q0FDRjtBQXhCRCxtQ0F3QkM7QUFaTztJQURMLElBQUEsZ0NBQXdCLEdBQUU7SUFNeEIsV0FBQSxJQUFBLHFCQUFhLEdBQUUsQ0FBQTs7Ozt5REFNakIifQ==