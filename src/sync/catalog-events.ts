import { Modules } from "@medusajs/framework/utils"
import type {
  IEventBusModuleService,
  MedusaContainer,
} from "@medusajs/framework/types"
const pending = new WeakMap<
  IEventBusModuleService,
  { slot: number; queued: Promise<void> }
>()
export const catalogReconciliation = "google-sheets-sync.catalog-changed"
export function queueCatalogReconciliation(container: MedusaContainer) {
  const bus = container.resolve<IEventBusModuleService>(Modules.EVENT_BUS)
  const now = Date.now(),
    windowMs = 2000,
    slot = Math.floor(now / windowMs)
  const latest = pending.get(bus)
  if (latest?.slot === slot) return latest.queued
  // Deliver after the bucket closes, so changes committed during a running
  // reconciliation are assigned a subsequent job. Redis deduplicates replicas.
  const queued = bus
    .emit(
      { name: catalogReconciliation, data: {} },
      { jobId: "sheet-catalog-" + slot, delay: (slot + 1) * windowMs - now }
    )
    .catch((error) => {
      if (pending.get(bus)?.slot === slot) pending.delete(bus)
      throw error
    })
  pending.set(bus, { slot, queued })
  return queued
}
