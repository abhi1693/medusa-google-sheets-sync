import type { MedusaContainer } from "@medusajs/framework/types"
import { synchronize } from "../sync/service"
export default async function reconcile(scope: MedusaContainer) {
  await synchronize(scope, "reconcile")
}
export const config = {
  name: "google-sheets-sync-reconcile",
  schedule: "* * * * *",
}
