import SheetSyncService from "./service";
declare const _default: import("@medusajs/types").ModuleExports<typeof SheetSyncService> & {
    linkable: {
        readonly sheetSyncEdit: {
            id: {
                serviceName: "googleSheetsSync";
                field: "sheetSyncEdit";
                linkable: "sheet_sync_edit_id";
                primaryKey: "id";
            };
            toJSON: () => {
                serviceName: "googleSheetsSync";
                field: "sheetSyncEdit";
                linkable: "sheet_sync_edit_id";
                primaryKey: "id";
            };
        };
        readonly sheetSyncState: {
            id: {
                serviceName: "googleSheetsSync";
                field: "sheetSyncState";
                linkable: "sheet_sync_state_id";
                primaryKey: "id";
            };
            toJSON: () => {
                serviceName: "googleSheetsSync";
                field: "sheetSyncState";
                linkable: "sheet_sync_state_id";
                primaryKey: "id";
            };
        };
        readonly sheetSyncConfiguration: {
            id: {
                serviceName: "googleSheetsSync";
                field: "sheetSyncConfiguration";
                linkable: "sheet_sync_configuration_id";
                primaryKey: "id";
            };
            toJSON: () => {
                serviceName: "googleSheetsSync";
                field: "sheetSyncConfiguration";
                linkable: "sheet_sync_configuration_id";
                primaryKey: "id";
            };
        };
    };
};
export default _default;
