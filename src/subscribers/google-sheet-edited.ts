import type { SubscriberArgs, SubscriberConfig } from "@medusajs/framework"
import { synchronize } from "../sync/service"
export default async function edited({
  container,
}: SubscriberArgs<{ id: string }>) {
  await synchronize(container, "reconcile")
}
export const config: SubscriberConfig = { event: "google-sheets-sync.edited" }
