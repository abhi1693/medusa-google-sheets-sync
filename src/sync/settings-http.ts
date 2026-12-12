import type {
  AuthenticatedMedusaRequest,
  MedusaResponse,
} from "@medusajs/framework/http"
import {
  changeSettings,
  moduleFor,
  listWorksheetColumns,
  readSettings,
  SettingsError,
} from "./settings"

export async function settingsRequest(
  req: AuthenticatedMedusaRequest,
  res: MedusaResponse,
  action: "read" | "save" | "verify" | "columns"
) {
  res.setHeader("Cache-Control", "private, no-store")
  const config = moduleFor(req.scope).config
  if (
    req.auth_context?.actor_type !== "user" ||
    !req.auth_context.actor_id ||
    !(await config.authorize(
      req,
      action === "read" ? "settings.view" : "settings.manage"
    ))
  )
    return res.sendStatus(403)
  try {
    if (action === "columns")
      return res.json(await listWorksheetColumns(req.scope))
    if (action === "verify")
      return res.json(await changeSettings(req.scope, req.body, true))
    if (action === "save") {
      const result = await changeSettings(
        req.scope,
        req.body,
        false,
        req.auth_context.actor_id
      )
      if ("url" in result) return res.json(result)
    }
    return res.json({
      ...(await readSettings(req.scope)),
      canManage: await config.authorize(req, "settings.manage"),
    })
  } catch (err) {
    if (err instanceof SettingsError)
      return res.status(err.status).json({ message: err.message })
    return res.status(503).json({
      message: "Settings could not be loaded or saved. Refresh and try again.",
    })
  }
}
