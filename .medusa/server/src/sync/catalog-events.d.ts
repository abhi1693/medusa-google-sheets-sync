import type { MedusaContainer } from "@medusajs/framework/types";
export declare const catalogReconciliation = "google-sheets-sync.catalog-changed";
export declare function queueCatalogReconciliation(container: MedusaContainer): Promise<void>;
