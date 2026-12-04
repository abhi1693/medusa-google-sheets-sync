import type { SubscriberArgs, SubscriberConfig } from "@medusajs/framework"
import { catalogReconciliation } from "../sync/catalog-events"
import { synchronize } from "../sync/service"
export default async function reconcileCatalog({ container }: SubscriberArgs) {
  await synchronize(container, "store-event")
}
export const config: SubscriberConfig = {
  event: catalogReconciliation,
  context: { subscriberId: "google-sheets-sync-reconcile-catalog" },
}
