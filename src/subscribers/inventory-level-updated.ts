import type { SubscriberArgs, SubscriberConfig } from "@medusajs/framework"
import {
  InventoryEvents,
  InventoryLevelWorkflowEvents,
} from "@medusajs/framework/utils"
import { queueCatalogReconciliation } from "../sync/catalog-events"

export default async function inventoryLevelUpdated({
  container,
}: SubscriberArgs<{ id: string }>) {
  await queueCatalogReconciliation(container)
}

export const config: SubscriberConfig = {
  event: [
    InventoryEvents.INVENTORY_LEVEL_UPDATED,
    InventoryLevelWorkflowEvents.UPDATED,
  ],
  context: { subscriberId: "google-sheets-sync-inventory-level-updated" },
}
