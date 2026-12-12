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
            state.intent = { sku, field, value };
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiam91cm5hbC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2pvdXJuYWwudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7QUFJQSxrQ0ErREM7QUFuRUQsNkNBQXdDO0FBSWpDLEtBQUssVUFBVSxXQUFXLENBQy9CLE9BQXlCLEVBQ3pCLE9BQWUsRUFDZixLQUFnQjtJQUVoQixNQUFNLE9BQU8sR0FBRyxNQUFNLE9BQU8sQ0FBQyxrQkFBa0IsQ0FDOUMsRUFBRSxPQUFPLEVBQUUsRUFDWCxFQUFFLElBQUksRUFBRSxJQUFJLEVBQUUsS0FBSyxFQUFFLEVBQUUsVUFBVSxFQUFFLEtBQUssRUFBRSxFQUFFLEVBQUUsS0FBSyxFQUFFLEVBQUUsQ0FDeEQsQ0FBQTtJQUNELE1BQU0sR0FBRyxHQUFHLElBQUksR0FBRyxDQUFDLE9BQU8sQ0FBQyxHQUFHLENBQUMsQ0FBQyxHQUFHLEVBQUUsRUFBRSxDQUFDLEdBQUcsQ0FBQyxFQUFFLENBQUMsQ0FBQyxDQUFBO0lBQ2pELE1BQU0sSUFBSSxHQUFHLElBQUksR0FBRyxDQUFDLEtBQUssQ0FBQyxRQUFRLEVBQUUsR0FBRyxDQUFDLENBQUMsR0FBRyxFQUFFLEVBQUUsQ0FBQyxDQUFDLEdBQUcsQ0FBQyxHQUFHLEVBQUUsR0FBRyxDQUFDLENBQUMsQ0FBQyxDQUFBO0lBQ2xFLEtBQUssTUFBTSxLQUFLLElBQUksT0FBTyxFQUFFLENBQUM7UUFDNUIsTUFBTSxPQUFPLEdBQUcsS0FBSyxDQUFDLElBQTBCLENBQUE7UUFDaEQsTUFBTSxFQUFFLEdBQUcsRUFBRSxLQUFLLEVBQUUsS0FBSyxFQUFFLEdBQUcsT0FBTyxDQUFBO1FBQ3JDLElBQUksS0FBSyxDQUFDLE1BQU0sRUFBRSxHQUFHLEtBQUssR0FBRyxJQUFJLEtBQUssQ0FBQyxNQUFNLENBQUMsS0FBSyxLQUFLLEtBQUs7WUFDM0QsS0FBSyxDQUFDLE1BQU0sR0FBRyxJQUFJLENBQUE7UUFDckIsSUFBSSxPQUFPLENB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