import type { Context } from "@medusajs/framework/types";
import type { SyncOptions, SyncState } from "../../sync/types";
declare const SheetSyncService_base: import("@medusajs/framework/utils").MedusaServiceReturnType<import("@medusajs/framework/utils").ModelConfigurationsToConfigTemplate<{
    readonly SheetSyncEdit: import("@medusajs/framework/utils").DmlEntity<import("@medusajs/framework/utils").DMLEntitySchemaBuilder<{
        id: import("@medusajs/framework/utils").PrimaryKeyModifier<string, import("@medusajs/framework/utils").IdProperty>;
        binding: import("@medusajs/framework/utils").TextProperty;
        data: import("@medusajs/framework/utils").JSONProperty<NoInfer<Record<string, unknown>>>;
    }>, "sheet_sync_edit">;
    readonly SheetSyncState: import("@medusajs/framework/utils").DmlEntity<import("@medusajs/framework/utils").DMLEntitySchemaBuilder<{
        id: import("@medusajs/framework/utils").PrimaryKeyModifier<string, import("@medusajs/framework/utils").TextProperty>;
        data: import("@medusajs/framework/utils").JSONProperty<NoInfer<Record<string, unknown>>>;
    }>, "sheet_sync_state">;
    readonly SheetSyncConfiguration: import("@medusajs/framework/utils").DmlEntity<import("@medusajs/framework/utils").DMLEntitySchemaBuilder<{
        id: import("@medusajs/framework/utils").PrimaryKeyModifier<string, import("@medusajs/framework/utils").TextProperty>;
        revision: import("@medusajs/framework/utils").NumberProperty;
        data: import("@medusajs/framework/utils").JSONProperty<NoInfer<Record<string, unknown>>>;
    }>, "sheet_sync_configuration">;
}>>;
export default class SheetSyncService extends SheetSyncService_base {
    readonly config: SyncOptions;
    constructor(container: Record<string, unknown>, options: SyncOptions);
    checkpointBinding(id: string, state: SyncState, exists: boolean, receipts: string[], context?: Context): Promise<void>;
}
export {};
