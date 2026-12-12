import type { AuthenticatedMedusaRequest, MedusaResponse } from "@medusajs/framework/http";
export declare function settingsRequest(req: AuthenticatedMedusaRequest, res: MedusaResponse, action: "read" | "save" | "verify" | "columns"): Promise<MedusaResponse>;
