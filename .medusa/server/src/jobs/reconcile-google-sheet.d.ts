import type { MedusaContainer } from "@medusajs/framework/types";
export default function reconcile(scope: MedusaContainer): Promise<void>;
export declare const config: {
    name: string;
    schedule: string;
};
