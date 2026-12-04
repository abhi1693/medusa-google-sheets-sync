import type { SubscriberArgs, SubscriberConfig } from "@medusajs/framework"
import {
  ProductWorkflowEvents,
  ProductVariantWorkflowEvents,
  PricingEvents,
} from "@medusajs/framework/utils"
import { queueCatalogReconciliation } from "../sync/catalog-events"

export default async function catalogUpdated({
  container,
}: SubscriberArgs<{ id: string }>) {
  await queueCatalogReconciliation(container)
}

export const config: SubscriberConfig = {
  event: [
    ProductWorkflowEvents.CREATED,
    ProductWorkflowEvents.UPDATED,
    ProductVariantWorkflowEvents.CREATED,
    ProductVariantWorkflowEvents.UPDATED,
    PricingEvents.PRICE_UPDATED,
  ],
  context: { subscriberId: "google-sheets-sync-catalog-updated" },
}
