import type { AuthenticatedMedusaRequest, MedusaResponse } from "@medusajs/framework/http";
export declare function manualSync(direction: "push" | "pull", req: AuthenticatedMedusaRequest, res: MedusaResponse): Promise<MedusaResponse>;
