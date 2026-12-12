export declare const SheetSyncEdit: import("@medusajs/framework/utils").DmlEntity<import("@medusajs/framework/utils").DMLEntitySchemaBuilder<{
    id: import("@medusajs/framework/utils").PrimaryKeyModifier<string, import("@medusajs/framework/utils").IdProperty>;
    binding: import("@medusajs/framework/utils").TextProperty;
    data: import("@medusajs/framework/utils").JSONProperty<NoInfer<Record<string, unknown>>>;
}>, "sheet_sync_edit">;
