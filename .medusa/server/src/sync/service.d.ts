import type { MedusaContainer } from "@medusajs/framework/types";
import type { AuthenticatedMedusaRequest } from "@medusajs/framework/http";
export { moduleFor } from "./settings";
export declare function status(scope: MedusaContainer): Promise<{
    configured: boolean;
    automatic: boolean;
    initialized: boolean;
    twoWay: boolean;
    locationId: string;
    rows: number;
    lastPush: string | null;
    lastRead: string | null;
    pendingExport: string | null;
    lastError: string | null;
    backup: string | null;
    recent: {
        sku: string;
        field: import("./types").Field;
        before: number | null;
        after: number;
        time: string;
    }[];
    issues: import("./types").Issue[];
}>;
export declare function adminStatus(req: AuthenticatedMedusaRequest): Promise<{
    canPush: boolean;
    canPull: boolean;
    configured: boolean;
    automatic: boolean;
    initialized: boolean;
    twoWay: boolean;
    locationId: string;
    rows: number;
    lastPush: string | null;
    lastRead: string | null;
    pendingExport: string | null;
    lastError: string | null;
    backup: string | null;
    recent: {
        sku: string;
        field: import("./types").Field;
        before: number | null;
        after: number;
        time: string;
    }[];
    issues: import("./types").Issue[];
}>;
export declare function synchronize(scope: MedusaContainer, direction: "push" | "pull" | "reconcile" | "store-event", level?: {
    id: string;
    qty: number;
}, cancelExport?: string, trigger?: {
    notificationId?: string;
    retryPrice?: {
        sku: string;
        value: number;
    };
}): Promise<void>;
