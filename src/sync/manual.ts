import type {
  AuthenticatedMedusaRequest,
  MedusaResponse,
} from "@medusajs/framework/http"
import { adminStatus, moduleFor, synchronize } from "./service"
import { Conflict } from "./catalog"
export async function manualSync(
  direction: "push" | "pull",
  req: AuthenticatedMedusaRequest,
  res: MedusaResponse
) {
  res.setHeader("Cache-Control", "private, no-store")
  if (
    req.auth_context?.actor_type !== "user" ||
    !req.auth_context.actor_id ||
    !(await moduleFor(req.scope).config.authorize?.(req, direction))
  )
    return res.sendStatus(403)
  try {
    const cancel = (req.body as { cancelExport?: unknown } | undefined)
      ?.cancelExport
    if (
      cancel !== undefined &&
      (direction !== "push" || typeof cancel !== "string" || !cancel)
    )
      return res
        .status(400)
        .json({ message: "Select the pending export to abandon." })
    await synchronize(req.scope, direction, undefined, cancel)
    return res.json(await adminStatus(req))
  } catch (error) {
    if (error instanceof Conflict)
      return res.status(409).json({ message: error.message })
    return res.status(503).json({
      message: "Sync did not complete. Check sync status before retrying.",
    })
  }
}
