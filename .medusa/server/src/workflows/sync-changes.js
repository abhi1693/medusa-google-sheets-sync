"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.syncChangesWorkflow = void 0;
exports.runChanges = runChanges;
const node_async_hooks_1 = require("node:async_hooks");
const workflows_sdk_1 = require("@medusajs/framework/workflows-sdk");
// Only the locked sync can authorize a batch. The generic Admin workflow run
// endpoint must never be able to supply arbitrary product or inventory writes.
// Keep the workbook, credentials and journal in the synchronous caller's scope.
const authorized = new node_async_hooks_1.AsyncLocalStorage();
const applyChanges = (0, workflows_sdk_1.createStep)("apply-google-sheets-changes", async (input) => {
    const batch = authorized.getStore();
    if (!batch?.execute || !input.changes.length)
        throw Error("Start a sync from Google Sheets settings.");
    const execute = batch.execute;
    delete batch.execute;
    return new workflows_sdk_1.StepResponse(await execute());
});
exports.syncChangesWorkflow = (0, workflows_sdk_1.createWorkflow)({
    name: "google-sheets-sync-changes",
    store: true,
    retentionTime: 7 * 24 * 60 * 60,
}, (input) => new workflows_sdk_1.WorkflowResponse(applyChanges(input)));
async function runChanges(scope, changes, execute) {
    await authorized.run({ execute }, async () => {
        await (0, exports.syncChangesWorkflow)(scope).run({ input: { changes } });
    });
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic3luYy1jaGFuZ2VzLmpzIiwic291cmNlUm9vdCI6IiIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3dvcmtmbG93cy9zeW5jLWNoYW5nZXMudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBcUNBLGdDQVFDO0FBN0NELHVEQUFvRDtBQUNwRCxxRUFLMEM7QUFJMUMsNkVBQTZFO0FBQzdFLCtFQUErRTtBQUMvRSxnRkFBZ0Y7QUFDaEYsTUFBTSxVQUFVLEdBQUcsSUFBSSxvQ0FBaUIsRUFFcEMsQ0FBQTtBQUNKLE1BQU0sWUFBWSxHQUFHLElBQUEsMEJBQVUsRUFDN0IsNkJBQTZCLEVBQzdCLEtBQUssRUFBRSxLQUFnQyxFQUFFLEVBQUU7SUFDekMsTUFBTSxLQUFLLEdBQUcsVUFBVSxDQUFDLFFBQVEsRUFBRSxDQUFBO0lBQ25DLElBQUksQ0FBQyxLQUFLLEVBQUUsT0FBTyxJQUFJLENBQUMsS0FBSyxDQUFDLE9BQU8sQ0FBQyxNQUFNO1FBQzFDLE1BQU0sS0FBSyxDQUFDLDJDQUEyQyxDQUFDLENBQUE7SUFDMUQsTUFBTSxPQUFPLEdBQUcsS0FBSyxDQUFDLE9BQU8sQ0FBQTtJQUM3QixPQUFPLEtBQUssQ0FBQyxPQUFPLENBQUE7SUFDcEIsT0FBTyxJQUFJLDRCQUFZLENBQUMsTUFBTSxPQUFPLEVBQUUsQ0FBQyxDQUFBO0FBQzFDLENBQUMsQ0FDRixDQUFBO0FBQ1ksUUFBQSxtQkFBbUIsR0FBRyxJQUFBLDhCQUFjLEVBQy9DO0lBQ0UsSUFBSSxFQUFFLDRCQUE0QjtJQUNsQyxLQUFLLEVBQUUsSUFBSTtJQUNYLGFBQWEsRUFBRSxDQUFDLEdBQUcsRUFBRSxHQUFHLEVBQUUsR0FBRyxFQUFFO0NBQ2hDLEVBQ0QsQ0FBQyxLQUFnQyxFQUFFLEVBQUUsQ0FDbkMsSUFBSSxnQ0FBZ0IsQ0FBQyxZQUFZLENBQUMsS0FBSyxDQUFDLENBQUMsQ0FDNUMsQ0FBQTtBQUVNLEtBQUssVUFBVSxVQUFVLENBQzlCLEtBQXNCLEVBQ3RCLE9BQXFCLEVBQ3JCLE9BQWtDO0lBRWxDLE1BQU0sVUFBVSxDQUFDLEdBQUcsQ0FBQyxFQUFFLE9BQU8sRUFBRSxFQUFFLEtBQUssSUFBSSxFQUFFO1FBQzNDLE1BQU0sSUFBQSwyQkFBbUIsRUFBQyxLQUFLLENBQUMsQ0FBQyxHQUFHLENBQUMsRUFBRSxLQUFLLEVBQUUsRUFBRSxPQUFPLEVBQUUsRUFBRSxDQUFDLENBQUE7SUFDOUQsQ0FBQyxDQUFDLENBQUE7QUFDSixDQUFDIn0=