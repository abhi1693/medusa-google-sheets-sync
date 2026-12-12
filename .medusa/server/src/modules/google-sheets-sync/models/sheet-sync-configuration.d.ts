export declare const SheetSyncConfiguration: import("@medusajs/framework/utils").DmlEntity<import("@medusajs/framework/utils").DMLEntitySchemaBuilder<{
    id: import("@medusajs/framework/utils").PrimaryKeyModifier<string, import("@medusajs/framework/utils").TextProperty>;
    revision: import("@medusajs/framework/utils").NumberProperty;
    data: import("@medusajs/framework/utils").JSONProperty<NoInfer<Record<string, unknown>>>;
}>, "sheet_sync_configuration">;
