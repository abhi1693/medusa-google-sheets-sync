import { Module } from "@medusajs/framework/utils"
import SheetSyncService from "./service"
export default Module("googleSheetsSync", { service: SheetSyncService })
