import type { MedusaContainer } from "@medusajs/framework/types";
import type { CatalogRow, Field, SyncSettings } from "./types";
export declare function catalog(container: MedusaContainer, options: SyncSettings, sku?: string): Promise<CatalogRow[]>;
export declare function stockMappingProblem(before: CatalogRow, current: CatalogRow): string | undefined;
export declare class Conflict extends Error {
}
export declare function applyValue(container: MedusaContainer, config: SyncSettings, baseline: CatalogRow, current: CatalogRow, field: Field, value: number, observedSince: string | null): Promise<string | undefined>;
