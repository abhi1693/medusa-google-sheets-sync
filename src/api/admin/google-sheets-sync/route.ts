import type {
  AuthenticatedMedusaRequest,
  MedusaResponse,
} from "@medusajs/framework/http"
import { moduleFor, adminStatus } from "../../../sync/service"

export async function GET(
  req: AuthenticatedMedusaRequest,
  res: MedusaResponse
) {
  res.setHeader("Cache-Control", "private, no-store")
  if (
    req.auth_context?.actor_type !== "user" ||
    !req.auth_context.actor_id ||
    !(await moduleFor(req.scope).config.authorize?.(req, "view"))
  )
    return res.sendStatus(403)
  return res.json(await adminStatus(req))
}
