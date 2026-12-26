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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoic3luYy1jaGFuZ2VzLmpzIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvd29ya2Zsb3dzL3N5bmMtY2hhbmdlcy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7O0FBQUEsdURBQW9EO0FBQ3BELHFFQUswQztBQUkxQyx5RUFBeUU7QUFDekUsNkVBQTZFO0FBQzdFLE1BQU0sVUFBVSxHQUFHLElBQUksb0NBQWlCLEVBQXNCLENBQUE7QUFDOUQsU0FBUyxPQUFPLENBQTRCLEdBQU07SUFDaEQsTUFBTSxLQUFLLEdBQUcsVUFBVSxDQUFDLFFBQVEsRUFBRSxDQUFBO0lBQ25DLE1BQU0sSUFBSSxHQUFHLEtBQUssRUFBRSxDQUFDLEdBQUcsQ0FBQyxDQUFBO0lBQ3pCLElBQUksQ0FBQyxLQUFLLElBQUksQ0FBQyxJQUFJO1FBQUUsTUFBTSxLQUFLLENBQUMsMkNBQTJDLENBQUMsQ0FBQTtJQUM3RSxPQUFPLEtBQUssQ0FBQyxHQUFHLENBQUMsQ0FBQTtJQUNqQixPQUFPLElBQUksQ0FBQTtBQUNiLENBQUM7QUFFRCxNQUFNLE1BQU0sR0FBRyxJQUFBLDBCQUFVLEVBQ3ZCLGtCQUFrQixFQUNsQixLQUFLLEVBQUUsQ0FBUSxFQUFFLEVBQUUsQ0FBQyxJQUFJLDRCQUFZLENBQUMsTUFBTSxPQUFPLENBQUMsUUFBUSxDQUFDLEVBQUUsQ0FBQyxDQUNoRSxDQUFBO0FBQ0QsTUFBTSxLQUFLLEdBQUcsSUFBQSwwQkFBVSxFQUN0Qix1QkFBdUIsRUFDdkIsS0FBSyxFQUFFLENBQTJDLEVBQUUsRUFBRSxDQUNwRCxJQUFJLDRCQUFZLENBQUMsTUFBTSxPQUFPLENBQUMsWUFBWSxDQUFDLEVBQUUsQ0FBQyxDQUNsRCxDQUFBO0FBQ0QsTUFBTSxJQUFJLEdBQUcsSUFBQSwwQkFBVSxFQUNyQiwyQkFBMkIsRUFDM0IsS0FBSyxFQUFFLENBQStDLEVBQUUsRUFBRSxDQUN4RCxJQUFJLDRCQUFZLENBQUMsTUFBTSxPQUFPLENBQUMsYUFBYSxDQUFDLEVBQUUsQ0FBQyxDQUNuRCxDQUFBO0FBQ0QsTUFBTSxNQUFNLEdBQUcsSUFBQSwwQkFBVSxFQUN2QiwwQkFBMEIsRUFDMUIsS0FBSyxFQUFFLENBQWdELEVBQUUsRUFBRSxDQUN6RCxJQUFJLDRCQUFZLENBQUMsTUFBTSxPQUFPLENBQUMsUUFBUSxDQUFDLEVBQUUsQ0FBQyxDQUM5QyxDQUFBO0FBQ1ksUUFBQSxtQkFBbUIsR0FBRyxJQUFBLDhCQUFjLEVBQy9DO0lBQ0UsSUFBSSxFQUFFLDRCQUE0QjtJQUNsQyxLQUFLLEVBQUUsSUFBSTtJQUNYLGFBQWEsRUFBRSxDQUFDLEdBQUcsRUFBRSxHQUFHLEVBQUUsR0FBRyxFQUFFO0NBQ2hDLEVBQ0QsQ0FBQyxLQUFZLEVBQUUsRUFBRTtJQUNmLE1BQU0sV0FBVyxHQUFHLE1BQU0sQ0FBQyxLQUFLLENBQUMsQ0FBQTtJQUNqQyxNQUFNLFdBQVcsR0FBRyxLQUFLLENBQUMsV0FBVyxDQUFDLENBQUE7SUFDdEMsTUFBTSxLQUFLLEdBQUcsSUFBSSxDQUFDLFdBQVcsQ0FBQyxDQUFBO0lBQy9CLE1BQU0sTUFBTSxHQUFHLE1BQU0sQ0FBQyxLQUFLLENBQUMsQ0FBQTtJQUM1QixPQUFPLElBQUksZ0NBQWdCLENBQUMsRUFBRSxXQUFXLEVBQUUsV0FBVyxFQUFFLEtBQUssRUFBRSxNQUFNLEVBQUUsQ0FBQyxDQUFBO0FBQzFFLENBQUMsQ0FDRixDQUFBO0FBQ00sS0FBSyxxQkFDVixLQUFzQixFQUN0QixPQUFlLEVBQ2YsT0FBcUIsRUFDckIsS0FBZ0I7SUFFaEIsTUFBTSxVQUFVLENBQUMsR0FBRyxDQUFDLEVBQUUsR0FBRyxLQUFLLEVBQUUsRUFBRSxLQUFLLElBQUksRUFBRTtRQUM1QyxNQUFNLElBQUEsUUFBQSxtQkFBbUIsRUFBQyxLQUFLLENBQUMsQ0FBQyxHQUFHLENBQUMsRUFBRSxLQUFLLEVBQUUsRUFBRSxPQUFPLEVBQUUsT0FBTyxFQUFFLEVBQUUsQ0FBQyxDQUFBO0lBQ3ZFLENBQUMsQ0FBQyxDQUFBO0FBQ0osQ0FBQyJ9