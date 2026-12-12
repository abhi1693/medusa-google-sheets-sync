import { createHash } from "node:crypto"
import type SheetSyncService from "../modules/google-sheets-sync/service"
import type { Receipt, SyncState } from "./types"

export async function openJournal(
  service: SheetSyncService,
  binding: string,
  state: SyncState
) {
  const entries = await service.listSheetSyncEdits(
    { binding },
    { take: null, order: { created_at: "ASC", id: "ASC" } }
  )
  const ids = new Set(entries.map((row) => row.id))
  const rows = new Map(state.baseline?.map((row) => [row.sku, row]))
  for (const entry of entries) {
    const receipt = entry.data as unknown as Receipt
    const { sku, field, value } = receipt
    if (state.intent?.sku === sku && state.intent.field === field)
      state.intent = null
    if (receipt.issue) {
      state.issues = state.issues.filter(
        (i) => i.sku !== sku || i.field !== field
      )
      state.issues.push(receipt.issue)
    } else if (receipt.applied) {
      const row = rows.get(sku)
      if (row) {
        row[field] = value
        if (receipt.priceId) row.priceId = receipt.priceId
        if (receipt.stockVersion) row.stockVersion = receipt.stockVersion
      }
      if (
        receipt.time &&
        !state.recent.some(
          (r) => r.sku === sku && r.field === field && r.time === receipt.time
        )
      )
        state.recent = [
          {
            sku,
            field,
            before: receipt.before ?? null,
            after: value,
            time: receipt.time,
          },
          ...state.recent,
        ].slice(0, 100)
    } else
      state.intent = {
        sku,
        field,
        value,
        attempts: receipt.attempts,
        observedSince: receipt.observedSince,
        ...(receipt.creatingPrice ? { creatingPrice: true } : {}),
      }
  }
  return {
    async checkpoint(receipt: Receipt) {
      const id = createHash("sha256")
        .update(JSON.stringify([binding, receipt.sku, receipt.field]))
        .digest("hex")
      if (ids.has(id))
        await service.updateSheetSyncEdits({ id, data: { ...receipt } })
      else {
        await service.createSheetSyncEdits({
          id,
          binding,
          data: { ...receipt },
        })
        ids.add(id)
      }
    },
    ids,
  }
}
