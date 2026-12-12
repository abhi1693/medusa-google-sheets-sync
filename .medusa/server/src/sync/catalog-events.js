"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.catalogReconciliation = void 0;
exports.queueCatalogReconciliation = queueCatalogReconciliation;
const utils_1 = require("@medusajs/framework/utils");
const pending = new WeakMap();
exports.catalogReconciliation = "google-sheets-sync.catalog-changed";
function queueCatalogReconciliation(container) {
    const bus = container.resolve(utils_1.Modules.EVENT_BUS);
    const now = Date.now(), windowMs = 2000, slot = Math.floor(now / windowMs);
    const latest = pending.get(bus);
    if (latest?.slot === slot)
        return latest.queued;
    // Deliver after the bucket closes, so changes committed during a running
    // reconciliation are assigned a subsequent job. Redis deduplicates replicas.
    const queued = bus
        .emit({ name: exports.catalogReconciliation, data: {} }, { jobId: "sheet-catalog-" + slot, delay: (slot + 1) * windowMs - now })
        .catch((error) => {
        if (pending.get(bus)?.slot === slot)
            pending.delete(bus);
        throw error;
    });
    pending.set(bus, { slot, queued });
    return queued;
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy1ldmVudHMuanMiLCJzb3VyY2VSb290IjoiIiwic291cmNlcyI6WyIuLi8uLi8uLi8uLi9zcmMvc3luYy9jYXRhbG9nLWV2ZW50cy50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFVQSxnRUFvQkM7QUE5QkQscURBQW1EO0FBS25ELE1BQU0sT0FBTyxHQUFHLElBQUksT0FBTyxFQUd4QixDQUFBO0FBQ1UsUUFBQSxxQkFBcUIsR0FBRyxvQ0FBb0MsQ0FBQTtBQUN6RSxTQUFnQiwwQkFBMEIsQ0FBQyxTQUEwQjtJQUNuRSxNQUFNLEdBQUcsR0FBRyxTQUFTLENBQUMsT0FBTyxDQUF5QixlQUFPLENBQUMsU0FBUyxDQUFDLENBQUE7SUFDeEUsTUFBTSxHQUFHLEdBQUcsSUFBSSxDQUFDLEdBQUcsRUFBRSxFQUNwQixRQUFRLEdBQUcsSUFBSSxFQUNmLElBQUksR0FBRyxJQUFJLENBQUMsS0FBSyxDQUFDLEdBQUcsR0FBRyxRQUFRLENBQUMsQ0FBQTtJQUNuQyxNQUFNLE1BQU0sR0FBRyxPQUFPLENBQUMsR0FBRyxDQUFDLEdBQUcsQ0FBQyxDQUFBO0lBQy9CLElBQUksTUFBTSxFQUFFLElBQUksS0FBSyxJQUFJO1FBQUUsT0FBTyxNQUFNLENBQUMsTUFBTSxDQUFBO0lBQy9DLHlFQUF5RTtJQUN6RSw2RUFBNkU7SUFDN0UsTUFBTSxNQUFNLEdBQUcsR0FBRztTQUNmLElBQUksQ0FDSCxFQUFFLElBQUksRUFBRSw2QkFBcUIsRUFBRSxJQUFJLEVBQUUsRUFBRSxFQUFFLEVBQ3pDLEVBQUUsS0FBSyxFQUFFLGdCQUFnQixHQUFHLElBQUksRUFBRSxLQUFLLEVBQUUsQ0FBQyxJQUFJLEdBQUcsQ0FBQyxDQUFDLEdBQUcsUUFBUSxHQUFHLEdBQUcsRUFBRSxDQUN2RTtTQUNBLEtBQUssQ0FBQyxDQUFDLEtBQUssRUFBRSxFQUFFO1FBQ2YsSUFBSSxPQUFPLENBQUMsR0FBRyxDQUFDLEdBQUcsQ0FBQyxFQUFFLElBQUksS0FBSyxJQUFJO1lBQUUsT0FBTyxDQUFDLE1BQU0sQ0FBQyxHQUFHLENBQUMsQ0FBQTtRQUN4RCxNQUFNLEtBQUssQ0FBQTtJQUNiLENBQUMsQ0FBQyxDQUFBO0lBQ0osT0FBTyxDQUFDLEdBQUcsQ0FBQyxHQUFHLEVBQUUsRUFBRSxJQUFJLEVBQUUsTUFBTSxFQUFFLENBQUMsQ0FBQTtJQUNsQyxPQUFPLE1BQU0sQ0FBQTtBQUNmLENBQUMifQ==