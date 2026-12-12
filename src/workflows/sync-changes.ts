import { AsyncLocalStorage } from "node:async_hooks"
import {
  createStep,
  createWorkflow,
  StepResponse,
  WorkflowResponse,
} from "@medusajs/framework/workflows-sdk"
import type { MedusaContainer } from "@medusajs/framework/types"
import type { SyncChange, SyncResult } from "../sync/types"

// Only the locked sync can authorize a batch. The generic Admin workflow run
// endpoint must never be able to supply arbitrary product or inventory writes.
// Keep the workbook, credentials and journal in the synchronous caller's scope.
const authorized = new AsyncLocalStorage<{
  execute?: () => Promise<SyncResult>
}>()
const applyChanges = createStep(
  "apply-google-sheets-changes",
  async (input: { changes: SyncChange[] }) => {
    const batch = authorized.getStore()
    if (!batch?.execute || !input.changes.length)
      throw Error("Start a sync from Google Sheets settings.")
    const execute = batch.execute
    delete batch.execute
    return new StepResponse(await execute())
  }
)
export const syncChangesWorkflow = createWorkflow(
  {
    name: "google-sheets-sync-changes",
    store: true,
    retentionTime: 7 * 24 * 60 * 60,
  },
  (input: { changes: SyncChange[] }) =>
    new WorkflowResponse(applyChanges(input))
)

export async function runChanges(
  scope: MedusaContainer,
  changes: SyncChange[],
  execute: () => Promise<SyncResult>
) {
  await authorized.run({ execute }, async () => {
    await syncChangesWorkflow(scope).run({ input: { changes } })
  })
}
