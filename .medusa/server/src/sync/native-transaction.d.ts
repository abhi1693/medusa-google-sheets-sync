import type { Context, MedusaContainer } from "@medusajs/framework/types";
import { type EntityManager } from "@medusajs/framework/mikro-orm/core";
export declare function nativeTransaction<T>(scope: MedusaContainer, owner: "pricing" | "inventory", work: (ctx: Context<EntityManager>) => Promise<T>): Promise<T>;
