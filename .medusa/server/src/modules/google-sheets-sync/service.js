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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic2VydmljZS5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vLi4vc3JjL21vZHVsZXMvZ29vZ2xlLXNoZWV0cy1zeW5jL3NlcnZpY2UudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7Ozs7Ozs7Ozs7Ozs7QUFDQSxxREFJa0M7QUFDbEMsZ0ZBQTBFO0FBQzFFLGdFQUEwRDtBQUcxRCw4REFBd0Q7QUFFeEQsc0JBQXNDLFNBQVEsSUFBQSxxQkFBYSxFQUFDO0lBQzFELGFBQWEsRUFBYiwrQkFBYTtJQUNiLGNBQWMsRUFBZCxpQ0FBYztJQUNkLHNCQUFzQixFQUF0QixpREFBc0I7Q0FDdkIsQ0FBQztJQUNTLE1BQU0sQ0FBYTtJQUM1QixZQUFZLFNBQWtDLEVBQUUsT0FBb0I7UUFDbEUsS0FBSyxDQUFDLFNBQVMsQ0FBQyxDQUFBO1FBQ2hCLElBQUksQ0FBQyxNQUFNLEdBQUcsT0FBTyxDQUFBO0lBQ3ZCLENBQUM7SUFHSyxBQUFOLEtBQUssQ0FBQyxpQkFBaUIsQ0FDckIsRUFBVSxFQUNWLEtBQWdCLEVBQ2hCLE1BQWUsRUFDZixRQUFrQixFQUNELFVBQW1CLEVBQUU7UUFFdEMsTUFBTSxNQUFNLEdBQUcsRUFBRSxFQUFFLEVBQUUsSUFBSSxFQUFFLEVBQUUsR0FBRyxLQUFLLEVBQUUsRUFBRSxDQUFBO1FBQ3pDLElBQUksTUFBTTtZQUFFLE1BQU0sSUFBSSxDQUFDLHFCQUFxQixDQUFDLE1BQU0sRUFBRSxPQUFPLENBQUMsQ0FBQTs7WUFDeEQsTUFBTSxJQUFJLENBQUMscUJBQXFCLENBQUMsTUFBTSxFQUFFLE9BQU8sQ0FBQyxDQUFBO1FBQ3RELElBQUksUUFBUSxDQUFDLE1BQU07WUFBRSxNQUFNLElBQUksQ0FBQyxvQkFBb0IsQ0FBQyxRQUFRLEVBQUUsT0FBTyxDQUFDLENBQUE7SUFDekUsQ0FBQztDQUNGOztBQVpPO0lBREwsSUFBQSxnQ0FBd0IsR0FBRTtJQU14QixXQUFBLElBQUEscUJBQWEsR0FBRSxDQUFBOzs7O3lEQU1qQiJ9