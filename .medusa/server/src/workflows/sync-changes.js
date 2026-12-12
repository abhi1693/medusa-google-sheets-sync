"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.syncChangesWorkflow = void 0;
exports.runChanges = runChanges;
const node_async_hooks_1 = require("node:async_hooks");
const workflows_sdk_1 = require("@medusajs/framework/workflows-sdk");
// Only the locked sync authorizes work. Never accept a write via Admin's
// generic workflow endpoint or serialize credentials into execution history.
const authorized = new node_async_hooks_1.AsyncLocalStorage();
function consume(key) {
    const batch = authorized.getStore();
    const work = batch?.[key];
    if (!batch || !work)
        throw Error("Start a sync from Google Sheets settings.");
    delete batch[key];
    return work;
}
const prices = (0, workflows_sdk_1.createStep)("sync-base-prices", async (_) => new workflows_sdk_1.StepResponse(await consume("prices")()));
const stock = (0, workflows_sdk_1.createStep)("sync-stock-quantities", async (_) => new workflows_sdk_1.StepResponse(await consume("quantities")()));
const save = (0, workflows_sdk_1.createStep)("save-sync-and-patch-sheet", async (_) => new workflows_sdk_1.StepResponse(await consume("saveChanges")()));
const report = (0, workflows_sdk_1.createStep)("report-sheet-sync-status", async (_) => new workflows_sdk_1.StepResponse(await consume("report")()));
exports.syncChangesWorkflow = (0, workflows_sdk_1.createWorkflow)({
    name: "google-sheets-sync-changes",
    store: true,
    retentionTime: 7 * 24 * 60 * 60,
}, (input) => {
    const priceResult = prices(input);
    const stockResult = stock(priceResult);
    const saved = save(stockResult);
    const status = report(saved);
    return new workflows_sdk_1.WorkflowResponse({ priceResult, stockResult, saved, status });
});
async function runChanges(scope, trigger, changes, steps) {
    await authorized.run({ ...steps }, async () => {
        await (0, exports.syncChangesWorkflow)(scope).run({ input: { trigger, changes } });
    });
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic3luYy1jaGFuZ2VzLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3dvcmtmbG93cy9zeW5jLWNoYW5nZXMudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBc0RBLGdDQVNDO0FBL0RELHVEQUFvRDtBQUNwRCxxRUFLMEM7QUFJMUMseUVBQXlFO0FBQ3pFLDZFQUE2RTtBQUM3RSxNQUFNLFVBQVUsR0FBRyxJQUFJLG9DQUFpQixFQUFzQixDQUFBO0FBQzlELFNBQVMsT0FBTyxDQUE0QixHQUFNO0lBQ2hELE1BQU0sS0FBSyxHQUFHLFVBQVUsQ0FBQyxRQUFRLEVBQUUsQ0FBQTtJQUNuQyxNQUFNLElBQUksR0FBRyxLQUFLLEVBQUUsQ0FBQyxHQUFHLENBQUMsQ0FBQTtJQUN6QixJQUFJLENBQUMsS0FBSyxJQUFJLENBQUMsSUFBSTtRQUFFLE1BQU0sS0FBSyxDQUFDLDJDQUEyQyxDQUFDLENBQUE7SUFDN0UsT0FBTyxLQUFLLENBQUMsR0FBRyxDQUFDLENBQUE7SUFDakIsT0FBTyxJQUFJLENBQUE7QUFDYixDQUFDO0FBRUQsTUFBTSxNQUFNLEdBQUcsSUFBQSwwQkFBVSxFQUN2QixrQkFBa0IsRUFDbEIsS0FBSyxFQUFFLENBQVEsRUFBRSxFQUFFLENBQUMsSUFBSSw0QkFBWSxDQUFDLE1BQU0sT0FBTyxDQUFDLFFBQVEsQ0FBQyxFQUFFLENBQUMsQ0FDaEUsQ0FBQTtBQUNELE1BQU0sS0FBSyxHQUFHLElBQUEsMEJBQVUsRUFDdEIsdUJBQXVCLEVBQ3ZCLEtBQUssRUFBRSxDQUEyQyxFQUFFLEVBQUUsQ0FDcEQsSUFBSSw0QkFBWSxDQUFDLE1BQU0sT0FBTyxDQUFDLFlBQVksQ0FBQyxFQUFFLENBQUMsQ0FDbEQsQ0FBQTtBQUNELE1BQU0sSUFBSSxHQUFHLElBQUEsMEJBQVUsRUFDckIsMkJBQTJCLEVBQzNCLEtBQUssRUFBRSxDQUErQyxFQUFFLEVBQUUsQ0FDeEQsSUFBSSw0QkFBWSxDQUFDLE1BQU0sT0FBTyxDQUFDLGFBQWEsQ0FBQyxFQUFFLENBQUMsQ0FDbkQsQ0FBQTtBQUNELE1BQU0sTUFBTSxHQUFHLElBQUEsMEJBQVUsRUFDdkIsMEJBQTBCLEVBQzFCLEtBQUssRUFBRSxDQUFnRCxFQUFFLEVBQUUsQ0FDekQsSUFBSSw0QkFBWSxDQUFDLE1BQU0sT0FBTyxDQUFDLFFBQVEsQ0FBQyxFQUFFLENBQUMsQ0FDOUMsQ0FBQTtBQUNZLFFBQUEsbUJBQW1CLEdBQUcsSUFBQSw4QkFBYyxFQUMvQztJQUNFLElBQUksRUFBRSw0QkFBNEI7SUFDbEMsS0FBSyxFQUFFLElBQUk7SUFDWCxhQUFhLEVBQUUsQ0FBQyxHQUFHLEVBQUUsR0FBRyxFQUFFLEdBQUcsRUFBRTtDQUNoQyxFQUNELENBQUMsS0FBWSxFQUFFLEVBQUU7SUFDZixNQUFNLFdBQVcsR0FBRyxNQUFNLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDakMsTUFBTSxXQUFXLEdBQUcsS0FBSyxDQUFDLFdBQVcsQ0FBQyxDQUFBO0lBQ3RDLE1BQU0sS0FBSyxHQUFHLElBQUksQ0FBQyxXQUFXLENBQUMsQ0FBQTtJQUMvQixNQUFNLE1BQU0sR0FBRyxNQUFNLENBQUMsS0FBSyxDQUFDLENBQUE7SUFDNUIsT0FBTyxJQUFJLGdDQUFnQixDQUFDLEVBQUUsV0FBVyxFQUFFLFdBQVcsRUFBRSxLQUFLLEVBQUUsTUFBTSxFQUFFLENBQUMsQ0FBQTtBQUMxRSxDQUFDLENBQ0YsQ0FBQTtBQUNNLEtBQUssVUFBVSxVQUFVLENBQzlCLEtBQXNCLEVBQ3RCLE9BQWUsRUFDZixPQUFxQixFQUNyQixLQUFnQjtJQUVoQixNQUFNLFVBQVUsQ0FBQyxHQUFHLENBQUMsRUFBRSxHQUFHLEtBQUssRUFBRSxFQUFFLEtBQUssSUFBSSxFQUFFO1FBQzVDLE1BQU0sSUFBQSwyQkFBbUIsRUFBQyxLQUFLLENBQUMsQ0FBQyxHQUFHLENBQUMsRUFBRSxLQUFLLEVBQUUsRUFBRSxPQUFPLEVBQUUsT0FBTyxFQUFFLEVBQUUsQ0FBQyxDQUFBO0lBQ3ZFLENBQUMsQ0FBQyxDQUFBO0FBQ0osQ0FBQyJ9