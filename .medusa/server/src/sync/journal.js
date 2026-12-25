"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.openJournal = openJournal;
const node_crypto_1 = require("node:crypto");
async function openJournal(service, binding, state) {
    const entries = await service.listSheetSyncEdits({ binding }, { take: null, order: { created_at: "ASC", id: "ASC" } });
    const ids = new Set(entries.map((row) => row.id));
    const rows = new Map(state.baseline?.map((row) => [row.sku, row]));
    for (const entry of entries) {
        const receipt = entry.data;
        const { sku, field, value } = receipt;
        if (state.intent?.sku === sku && state.intent.field === field)
            state.intent = null;
        if (receipt.issue) {
            state.issues = state.issues.filter((i) => i.sku !== sku || i.field !== field);
            state.issues.push(receipt.issue);
        }
        else if (receipt.applied) {
            const row = rows.get(sku);
            if (row) {
                row[field] = value;
                if (receipt.priceId)
                    row.priceId = receipt.priceId;
                if (receipt.stockVersion)
                    row.stockVersion = receipt.stockVersion;
            }
            if (receipt.time &&
                !state.recent.some((r) => r.sku === sku && r.field === field && r.time === receipt.time))
                state.recent = [
                    {
                        sku,
                        field,
                        before: receipt.before ?? null,
                        after: value,
                        time: receipt.time,
                    },
                    ...state.recent,
                ].slice(0, 100);
        }
        else
            state.intent = {
                sku,
                field,
                value,
                attempts: receipt.attempts,
                observedSince: receipt.observedSince,
                ...(receipt.creatingPrice ? { creatingPrice: true } : {}),
            };
    }
    return {
        async checkpoint(receipt) {
            const id = (0, node_crypto_1.createHash)("sha256")
                .update(JSON.stringify([binding, receipt.sku, receipt.field]))
                .digest("hex");
            if (ids.has(id))
                await service.updateSheetSyncEdits({ id, data: { ...receipt } });
            else {
                await service.createSheetSyncEdits({
                    id,
                    binding,
                    data: { ...receipt },
                });
                ids.add(id);
            }
        },
        ids,
    };
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiam91cm5hbC5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvam91cm5hbC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7QUFBQSw2Q0FBd0M7QUFJakMsS0FBSyxzQkFDVixPQUF5QixFQUN6QixPQUFlLEVBQ2YsS0FBZ0I7SUFFaEIsTUFBTSxPQUFPLEdBQUcsTUFBTSxPQUFPLENBQUMsa0JBQWtCLENBQzlDLEVBQUUsT0FBTyxFQUFFLEVBQ1gsRUFBRSxJQUFJLEVBQUUsSUFBSSxFQUFFLEtBQUssRUFBRSxFQUFFLFVBQVUsRUFBRSxLQUFLLEVBQUUsRUFBRSxFQUFFLEtBQUssRUFBRSxFQUFFLENBQ3hELENBQUE7SUFDRCxNQUFNLEdBQUcsR0FBRyxJQUFJLEdBQUcsQ0FBQyxPQUFPLENBQUMsR0FBRyxDQUFDLENBQUMsR0FBRyxFQUFFLEVBQUUsQ0FBQyxHQUFHLENBQUMsRUFBRSxDQUFDLENBQUMsQ0FBQTtJQUNqRCxNQUFNLElBQUksR0FBRyxJQUFJLEdBQUcsQ0FBQyxLQUFLLENBQUMsUUFBUSxFQUFFLEdBQUcsQ0FBQyxDQUFDLEdBQUcsRUFBRSxFQUFFLENBQUMsQ0FBQyxHQUFHLENBQUMsR0FBRyxFQUFFLEdBQUcsQ0FBQyxDQUFDLENBQUMsQ0FBQTtJQUNsRSxLQUFLLE1BQU0sS0FBSyxJQUFJLE9BQU8sRUFBRSxDQUFDO1FBQzVCLE1BQU0sT0FBTyxHQUFHLEtBQUssQ0FBQyxJQUEwQixDQUFBO1FBQ2hELE1BQU0sRUFBRSxHQUFHLEVBQUUsS0FBSyxFQUFFLEtBQUssRUFBRSxHQUFHLE9BQU8sQ0FBQTtRQUNyQyxJQUFJLEtBQUssQ0FBQyxNQUFNLEVBQUUsR0FBRyxLQUFLLEdBQUcsSUFBSSxLQUFLLENBQUMsTUFBTSxDQUFDLEtBQUssS0FBSyxLQUFLO1lBQzNELEtBQUssQ0FBQyxNQUFNLEdBQUcsSUFBSSxDQUFBO1FBQ3JCLElBQUksT0FBTyxDQUFDLEtBQUssRUFBRSxDQUFDO1lBQ2xCLEtBQUssQ0FBQyxNQUFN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