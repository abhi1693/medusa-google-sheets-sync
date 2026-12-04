import type { MedusaRequest, MedusaResponse } from "@medusajs/framework/http"
import type { IEventBusModuleService } from "@medusajs/framework/types"
import { Modules } from "@medusajs/framework/utils"
import { runtime } from "../../../sync/settings"
import { verifyNotification } from "../../../sync/notify"
export async function POST(req: MedusaRequest, res: MedusaResponse) {
  const { config } = await runtime(req.scope)
  const id = verifyNotification(config, req.body, req.get("X-Sheet-Signature"))
  if (!id) return res.sendStatus(401)
  if (!config.automatic) return res.sendStatus(202)
  await req.scope
    .resolve<IEventBusModuleService>(Modules.EVENT_BUS)
    .emit(
      { name: "google-sheets-sync.edited", data: { id } },
      { jobId: "sheet-edit-" + id }
    )
  return res.sendStatus(202)
}
