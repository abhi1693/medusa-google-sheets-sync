import { model } from "@medusajs/framework/utils"
export const SheetSyncEdit = model.define("sheet_sync_edit", {
  id: model.id().primaryKey(),
  binding: model.text().index(),
  data: model.json(),
})
