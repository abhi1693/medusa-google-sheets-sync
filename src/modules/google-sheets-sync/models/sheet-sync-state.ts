import { model } from "@medusajs/framework/utils"

export const SheetSyncState = model.define("sheet_sync_state", {
  id: model.text().primaryKey(),
  data: model.json(),
})
