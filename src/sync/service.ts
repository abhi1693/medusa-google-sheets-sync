import { runChanges } from "../workflows/sync-changes"
import { HeaderMismatch } from "./grid"
import type {
  IStockLocationService,
  ICurrencyModuleService,
  MedusaContainer,
} from "@medusajs/framework/types"
import type { AuthenticatedMedusaRequest } from "@medusajs/framework/http"
import { Modules } from "@medusajs/framework/utils"
import type SheetSyncService from "../modules/google-sheets-sync/service"
import { applyValue, catalog, Conflict } from "./catalog"
import { openJournal } from "./journal"
import { abandonExport, pull, push } from "./engine"
import { Workbook, WorkbookUnavailable } from "./google"
import { initialState, type ResolvedOptions, type SyncState } from "./types"

import { locked, moduleFor, runtime } from "./settings"
export { moduleFor } from "./settings"
async function load(service: SheetSyncService, id: string) {
  const [record] = await service.listSheetSyncStates({ id })
  return record ? (record.data as unknown as SyncState) : initialState()
}
export async function status(scope: MedusaContainer) {
  const { service, config, id, credentials } = await runtime(scope)
  const state = await load(service, id)
  return {
    configured: !!credentials && !!config.spreadsheetId && !!config.locationId,
    automatic: config.automatic,
    initialized: !!state.baseline,
    twoWay: config.twoWay !== false,
    locationId: config.locationId,
    rows: state.baseline?.length || 0,
    lastPush: state.lastPush,
    lastRead: state.lastRead,
    pendingExport: state.exportPlan?.backupTitle ?? null,
    lastError: state.lastError,
    backup: state.backup,
    recent: state.recent,
    issues: state.issues,
  }
}
export async function adminStatus(req: AuthenticatedMedusaRequest) {
  const { authorize } = moduleFor(req.scope).config
  return {
    ...(await status(req.scope)),
    canPush: await authorize(req, "push"),
    canPull: await authorize(req, "pull"),
  }
}

export async function synchronize(
  scope: MedusaContainer,
  direction: "push" | "pull" | "reconcile" | "store-event",
  level?: { id: string; qty: number },
  cancelExport?: string,
  trigger?: {
    notificationId?: string
    retryPrice?: { sku: string; value: number }
  }
) {
  return locked(scope, async () => {
    const { service, config, id, credentials } = await runtime(scope)
    const automatic = direction === "reconcile" || direction === "store-event"
    if (
      automatic &&
      (!config.automatic || (direction === "store-event" && !config.twoWay))
    )
      return
    if (!credentials || !config.spreadsheetId || !config.locationId) {
      if (automatic) return
      throw new Conflict(
        "Save a workbook, service-account key and stock location in Settings before syncing."
      )
    }
    const [record] = await service.listSheetSyncStates({ id })
    let persisted = !!record
    const state = record
      ? (record.data as unknown as SyncState)
      : initialState()
    if (
      level &&
      !state.sheetPlan &&
      !state.baseline?.some(
        (row) => row.levelId === level.id && row.qty !== level.qty
      )
    )
      return
    const journal = await openJournal(service, id, state)
    const save = async (state: SyncState, fold = true) => {
      await service.checkpointBinding(
        id,
        state,
        persisted,
        fold ? [...journal.ids] : []
      )
      persisted = true
      if (fold) journal.ids.clear()
    }
    if (direction !== "push" && !state.baseline && !state.exportPlan) {
      if (direction === "pull")
        throw new Conflict(
          "Run Store to Sheet once to populate the linked tab."
        )
      return
    }
    try {
      let headers = state.headers
      if (!headers) {
        const location = await scope
          .resolve<IStockLocationService>(Modules.STOCK_LOCATION)
          .retrieveStockLocation(config.locationId)
        headers = [
          "SKU",
          "Price (" + config.currencyCode.toUpperCase() + ")",
          location.name + " (Qty)",
        ]
      }
      state.headers = headers
      const currency = await scope
        .resolve<ICurrencyModuleService>(Modules.CURRENCY)
        .retrieveCurrency(config.currencyCode)
      const digits =
        "decimal_digits" in currency ? currency.decimal_digits : undefined
      if (
        typeof digits !== "number" ||
        !Number.isInteger(digits) ||
        digits < 0 ||
        digits > 100
      )
        throw new Conflict(
          "The selected currency has no supported decimal precision."
        )
      const resolved: ResolvedOptions = {
        ...config,
        currencyDigits: digits,
        headers: config.columnHeaders ?? headers,
        twoWay: direction === "pull" ? false : config.twoWay !== false,
      }
      const workbook = new Workbook(resolved, credentials)
      await workbook.checkActive()
      const ops = {
        workbook,
        report: async (reports: Parameters<Workbook["writeStatuses"]>[0]) => {
          try {
            await workbook.writeStatuses(reports)
          } catch (error) {
            if (
              error instanceof WorkbookUnavailable ||
              error instanceof HeaderMismatch
            )
              throw error
            throw new Conflict(
              "Store changes were checked, but the Sync status column could not be updated. Check worksheet edit access and retry."
            )
          }
        },
        catalog: () => catalog(scope, config),
        notificationId: trigger?.notificationId,
        retryPrice: trigger?.retryPrice,
        scheduled: direction === "reconcile" && !trigger?.notificationId,
        batch: runChanges.bind(
          null,
          scope,
          trigger?.notificationId ?? direction
        ),
        apply: applyValue.bind(null, scope, resolved),
        checkpoint: journal.checkpoint,
        save,
      }
      if (cancelExport !== undefined && direction === "push")
        await abandonExport(state, ops, cancelExport)
      else if (direction === "push") {
        await push(state, resolved, ops)
        await ops.report(
          (state.baseline || []).map((row) => ({
            values: [row.sku, row.price, row.qty],
            message: "Exported to sheet",
          }))
        )
      } else await pull(state, resolved, ops)
    } catch (error) {
      state.lastError =
        error instanceof Conflict ||
        error instanceof WorkbookUnavailable ||
        error instanceof HeaderMismatch
          ? error.message
          : "Sync failed. Check the workbook, Google access and worker logs."
      await save(state, false)
      if (
        error instanceof WorkbookUnavailable ||
        error instanceof HeaderMismatch
      )
        throw new Conflict(error.message)
      throw error instanceof Conflict ? error : new Error(state.lastError)
    }
  })
}
