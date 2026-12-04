import type { Context } from "@medusajs/framework/types"
import {
  MedusaContext,
  InjectTransactionManager,
  MedusaService,
} from "@medusajs/framework/utils"
import { SheetSyncConfiguration } from "./models/sheet-sync-configuration"
import { SheetSyncState } from "./models/sheet-sync-state"
import type { SyncOptions, SyncState } from "../../sync/types"

import { SheetSyncEdit } from "./models/sheet-sync-edit"

export default class SheetSyncService extends MedusaService({
  SheetSyncEdit,
  SheetSyncState,
  SheetSyncConfiguration,
}) {
  readonly config: SyncOptions
  constructor(container: Record<string, unknown>, options: SyncOptions) {
    super(container)
    this.config = options
  }

  @InjectTransactionManager()
  async checkpointBinding(
    id: string,
    state: SyncState,
    exists: boolean,
    receipts: string[],
    @MedusaContext() context: Context = {}
  ) {
    const record = { id, data: { ...state } }
    if (exists) await this.updateSheetSyncStates(record, context)
    else await this.createSheetSyncStates(record, context)
    if (receipts.length) await this.deleteSheetSyncEdits(receipts, context)
  }
}
