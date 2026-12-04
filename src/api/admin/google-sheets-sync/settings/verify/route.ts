import type {
  AuthenticatedMedusaRequest,
  MedusaResponse,
} from "@medusajs/framework/http"
import { settingsRequest } from "../../../../../sync/settings-http"
export async function POST(
  req: AuthenticatedMedusaRequest,
  res: MedusaResponse
) {
  return settingsRequest(req, res, "verify")
}
