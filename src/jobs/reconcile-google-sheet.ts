import type { MedusaContainer } from "@medusajs/framework/types"
import { synchronize } from "../sync/service"
export default async function reconcile(scope: MedusaContainer) {
  // Medusa runs jobs in a workflow step. Its service proxies wrap constructor
  // and replace transaction contexts. Use the registered services in a child
  // scope so the sync can open and verify its own per-field transactions.
  const sync = scope.createScope()
  try {
    await synchronize(sync, "reconcile")
  } finally {
    await sync.dispose()
  }
}
export const config = {
  name: "google-sheets-sync-reconcile",
  schedule: "* * * * *",
}
