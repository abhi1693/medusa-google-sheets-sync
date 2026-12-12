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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiam91cm5hbC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2pvdXJuYWwudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7QUFJQSxrQ0F3RUM7QUE1RUQsNkNBQXdDO0FBSWpDLEtBQUssVUFBVSxXQUFXLENBQy9CLE9BQXlCLEVBQ3pCLE9BQWUsRUFDZixLQUFnQjtJQUVoQixNQUFNLE9BQU8sR0FBRyxNQUFNLE9BQU8sQ0FBQyxrQkFBa0IsQ0FDOUMsRUFBRSxPQUFPLEVBQUUsRUFDWCxFQUFFLElBQUksRUFBRSxJQUFJLEVBQUUsS0FBSyxFQUFFLEVBQUUsVUFBVSxFQUFFLEtBQUssRUFBRSxFQUFFLEVBQUUsS0FBSyxFQUFFLEVBQUUsQ0FDeEQsQ0FBQTtJQUNELE1BQU0sR0FBRyxHQUFHLElBQUksR0FBRyxDQUFDLE9BQU8sQ0FBQyxHQUFHLENBQUMsQ0FBQyxHQUFHLEVBQUUsRUFBRSxDQUFDLEdBQUcsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFBO0lBQ2pELE1BQU0sSUFBSSxHQUFHLElBQUksR0FBRyxDQUFDLEtBQUssQ0FBQyxRQUFRLEVBQUUsR0FBRyxDQUFDLENBQUMsR0FBRyxFQUFFLEVBQUUsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxHQUFHLEVBQUUsR0FBRyxDQUFDLENBQUMsQ0FBQyxDQUFBO0lBQ2xFLEtBQUssTUFBTSxLQUFLLElBQUksT0FBTyxFQUFFLENBQUM7UUFDNUIsTUFBTSxPQUFPLEdBQUcsS0FBSyxDQUFDLElBQTBCLENBQUE7UUFDaEQsTUFBTSxFQUFFLEdBQUcsRUFBRSxLQUFLLEVBQUUsS0FBSyxFQUFFLEdBQUcsT0FBTyxDQUFBO1FBQ3JDLElBQUksS0FBSyxDQUFDLE1BQU0sRUFBRSxHQUFHLEtBQUssR0FBRyxJQUFJLEtBQUssQ0FBQyxNQUFNLENBQUMsS0FBSyxLQUFLLEtBQUs7WUFDM0QsS0FBSyxDQUFDLE1BQU0sR0FBRyxJQUFJLENBQUE7UUFDckIsSUFBSSxPQUFPLENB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