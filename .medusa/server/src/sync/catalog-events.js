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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiY2F0YWxvZy1ldmVudHMuanMiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2NhdGFsb2ctZXZlbnRzLnRzIl0sIm5hbWVzIjpbXSwibWFwcGluZ3MiOiI7Ozs7QUFBQSxxREFBbUQ7QUFLbkQsTUFBTSxPQUFPLEdBQUcsSUFBSSxPQUFPLEVBR3hCLENBQUE7QUFDVSxRQUFBLHFCQUFxQixHQUFHLG9DQUFvQyxDQUFBO0FBQ3pFLG9DQUEyQyxTQUEwQjtJQUNuRSxNQUFNLEdBQUcsR0FBRyxTQUFTLENBQUMsT0FBTyxDQUF5QixlQUFPLENBQUMsU0FBUyxDQUFDLENBQUE7SUFDeEUsTUFBTSxHQUFHLEdBQUcsSUFBSSxDQUFDLEdBQUcsRUFBRSxFQUNwQixRQUFRLEdBQUcsSUFBSSxFQUNmLElBQUksR0FBRyxJQUFJLENBQUMsS0FBSyxDQUFDLEdBQUcsR0FBRyxRQUFRLENBQUMsQ0FBQTtJQUNuQyxNQUFNLE1BQU0sR0FBRyxPQUFPLENBQUMsR0FBRyxDQUFDLEdBQUcsQ0FBQyxDQUFBO0lBQy9CLElBQUksTUFBTSxFQUFFLElBQUksS0FBSyxJQUFJO1FBQUUsT0FBTyxNQUFNLENBQUMsTUFBTSxDQUFBO0lBQy9DLHlFQUF5RTtJQUN6RSw2RUFBNkU7SUFDN0UsTUFBTSxNQUFNLEdBQUcsR0FBRztTQUNmLElBQUksQ0FDSCxFQUFFLElBQUksRUFBRSxRQUFBLHFCQUFxQixFQUFFLElBQUksRUFBRSxFQUFFLEVBQUUsRUFDekMsRUFBRSxLQUFLLEVBQUUsZ0JBQWdCLEdBQUcsSUFBSSxFQUFFLEtBQUssRUFBRSxDQUFDLElBQUksR0FBRyxDQUFDLENBQUMsR0FBRyxRQUFRLEdBQUcsR0FBRyxFQUFFLENBQ3ZFO1NBQ0EsS0FBSyxDQUFDLENBQUMsS0FBSyxFQUFFLEVBQUU7UUFDZixJQUFJLE9BQU8sQ0FBQyxHQUFHLENBQUMsR0FBRyxDQUFDLEVBQUUsSUFBSSxLQUFLLElBQUk7WUFBRSxPQUFPLENBQUMsTUFBTSxDQUFDLEdBQUcsQ0FBQyxDQUFBO1FBQ3hELE1BQU0sS0FBSyxDQUFBO0lBQ2IsQ0FBQyxDQUFDLENBQUE7SUFDSixPQUFPLENBQUMsR0FBRyxDQUFDLEdBQUcsRUFBRSxFQUFFLElBQUksRUFBRSxNQUFNLEVBQUUsQ0FBQyxDQUFBO0lBQ2xDLE9BQU8sTUFBTSxDQUFBO0FBQ2YsQ0FBQyJ9