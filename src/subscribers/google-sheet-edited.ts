import type { SubscriberArgs, SubscriberConfig } from "@medusajs/framework"
import { synchronize } from "../sync/service"
export default async function edited({
  container,
  event,
}: SubscriberArgs<{ id: string }>) {
  await synchronize(container, "reconcile", undefined, undefined, {
    notificationId: event.data.id,
  })
}
export const config: SubscriberConfig = { event: "google-sheets-sync.edited" }
