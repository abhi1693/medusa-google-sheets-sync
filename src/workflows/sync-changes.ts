import { AsyncLocalStorage } from "node:async_hooks"
import {
  createStep,
  createWorkflow,
  StepResponse,
  WorkflowResponse,
} from "@medusajs/framework/workflows-sdk"
import type { MedusaContainer } from "@medusajs/framework/types"
import type { SyncChange, SyncSteps } from "../sync/types"

// Only the locked sync authorizes work. Never accept a write via Admin's
// generic workflow endpoint or serialize credentials into execution history.
const authorized = new AsyncLocalStorage<Partial<SyncSteps>>()
function consume<K extends keyof SyncSteps>(key: K): SyncSteps[K] {
  const batch = authorized.getStore()
  const work = batch?.[key]
  if (!batch || !work) throw Error("Start a sync from Google Sheets settings.")
  delete batch[key]
  return work
}
type Input = { trigger: string; changes: SyncChange[] }
const prices = createStep(
  "sync-base-prices",
  async (_: Input) => new StepResponse(await consume("prices")())
)
const stock = createStep(
  "sync-stock-quantities",
  async (_: Awaited<ReturnType<SyncSteps["prices"]>>) =>
    new StepResponse(await consume("quantities")())
)
const save = createStep(
  "save-sync-and-patch-sheet",
  async (_: Awaited<ReturnType<SyncSteps["quantities"]>>) =>
    new StepResponse(await consume("saveChanges")())
)
const report = createStep(
  "report-sheet-sync-status",
  async (_: Awaited<ReturnType<SyncSteps["saveChanges"]>>) =>
    new StepResponse(await consume("report")())
)
export const syncChangesWorkflow = createWorkflow(
  {
    name: "google-sheets-sync-changes",
    store: true,
    retentionTime: 7 * 24 * 60 * 60,
  },
  (input: Input) => {
    const priceResult = prices(input)
    const stockResult = stock(priceResult)
    const saved = save(stockResult)
    const status = report(saved)
    return new WorkflowResponse({ priceResult, stockResult, saved, status })
  }
)
export async function runChanges(
  scope: MedusaContainer,
  trigger: string,
  changes: SyncChange[],
  steps: SyncSteps
) {
  await authorized.run({ ...steps }, async () => {
    await syncChangesWorkflow(scope).run({ input: { trigger, changes } })
  })
}
