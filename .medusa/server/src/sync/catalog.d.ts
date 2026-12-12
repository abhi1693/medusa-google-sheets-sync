import type { MedusaContainer } from "@medusajs/framework/types";
import type { CatalogRow, Field, SyncRow, SyncSettings } from "./types";
export declare function catalog(container: MedusaContainer, options: SyncSettings, sku?: string): Promise<CatalogRow[]>;
export declare function stockMappingProblem(current: CatalogRow): string | undefined;
export declare class Conflict extends Error {
}
export declare function applyValue(container: MedusaContainer, config: SyncSettings, baseline: SyncRow, current: CatalogRow, field: Field, value: number, observedSince: string | null): Promise<string | undefined>;
