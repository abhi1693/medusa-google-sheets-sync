import type {
  AuthenticatedMedusaRequest,
  MedusaResponse,
} from "@medusajs/framework/http"
import { manualSync } from "../../../../sync/manual"

export async function POST(
  req: AuthenticatedMedusaRequest,
  res: MedusaResponse
) {
  return manualSync("pull", req, res)
}
