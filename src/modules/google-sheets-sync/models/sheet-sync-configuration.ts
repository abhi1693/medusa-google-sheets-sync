import { model } from "@medusajs/framework/utils"

export const SheetSyncConfiguration = model.define("sheet_sync_configuration", {
  id: model.text().primaryKey(),
  revision: model.number(),
  data: model.json(),
})
