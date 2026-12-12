import type { MedusaContainer } from "@medusajs/framework/types";
import type { SyncChange, SyncSteps } from "../sync/types";
type Input = {
    trigger: string;
    changes: SyncChange[];
};
export declare const syncChangesWorkflow: import("@medusajs/framework/workflows-sdk").ReturnWorkflow<Input, {
    priceResult: import("../sync/types").SyncResult & import("@medusajs/framework/workflows-sdk").WorkflowDataProperties<import("../sync/types").SyncResult> & {
        config(config: {
            name?: string;
        } & Omit<import("@medusajs/orchestration").TransactionStepsDefinition, "next" | "uuid" | "action">): import("@medusajs/framework/workflows-sdk").WorkflowData<import("../sync/types").SyncResult>;
    } & import("@medusajs/framework/workflows-sdk").StepFunctionReturnConfig<import("../sync/types").SyncResult>;
    stockResult: import("../sync/types").SyncResult & import("@medusajs/framework/workflows-sdk").WorkflowDataProperties<import("../sync/types").SyncResult> & {
        config(config: {
            name?: string;
        } & Omit<import("@medusajs/orchestration").TransactionStepsDefinition, "next" | "uuid" | "action">): import("@medusajs/framework/workflows-sdk").WorkflowData<import("../sync/types").SyncResult>;
    } & import("@medusajs/framework/workflows-sdk").StepFunctionReturnConfig<import("../sync/types").SyncResult>;
    saved: {
        patched: number;
        added: number;
    } & import("@medusajs/framework/workflows-sdk").WorkflowDataProperties<{
        patched: number;
        added: number;
    }> & {
        config(config: {
            name?: string;
        } & Omit<import("@medusajs/orchestration").TransactionStepsDefinition, "next" | "uuid" | "action">): import("@medusajs/framework/workflows-sdk").WorkflowData<{
            patched: number;
            added: number;
        }>;
    } & import("@medusajs/framework/workflows-sdk").StepFunctionReturnConfig<{
        patched: number;
        added: number;
    }>;
    status: {
        issues: number;
    } & import("@medusajs/framework/workflows-sdk").WorkflowDataProperties<{
        issues: number;
    }> & {
        config(config: {
            name?: string;
        } & Omit<import("@medusajs/orchestration").TransactionStepsDefinition, "next" | "uuid" | "action">): import("@medusajs/framework/workflows-sdk").WorkflowData<{
            issues: number;
        }>;
    } & import("@medusajs/framework/workflows-sdk").StepFunctionReturnConfig<{
        issues: number;
    }>;
}, []>;
export declare function runChanges(scope: MedusaContainer, trigger: string, changes: SyncChange[], steps: SyncSteps): Promise<void>;
export {};
