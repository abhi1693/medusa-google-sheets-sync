"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.statusHeader = void 0;
exports.rowReports = rowReports;
const grid_1 = require("./grid");
exports.statusHeader = "Sync status";
function rowReports(grid, catalog, issues) {
    const bySku = new Map();
    for (const issue of issues) {
        const existing = bySku.get(issue.sku) || [];
        if (!existing.some((other) => other.field === issue.field && other.message === issue.message))
            existing.push(issue);
        bySku.set(issue.sku, existing);
    }
    return grid.slice(1).flatMap((values) => {
        if (values.every((value) => value === null || value === ""))
            return [];
        const sku = typeof values[0] === "string" ? values[0] : "";
        const problems = bySku.get(sku) || [];
        const store = catalog.get(sku);
        const rowError = problems.find((issue) => !issue.field);
        if (rowError || !store)
            return [
                {
                    values,
                    message: "Failed — " + (rowError?.message ?? "Unknown or missing SKU."),
                },
            ];
        const details = ["price", "qty"].flatMap((field, index) => {
            const value = (0, grid_1.sheetNumber)(values[index + 1]);
            const label = field === "price" ? "Price" : "Quantity";
            const problem = problems.find((issue) => issue.field === field);
            if (problem)
                return [label + " failed — " + problem.message];
            if (value === null || value === "")
                return [];
            return [
                label +
                    (value === store[field] ? " synced" : " differs from the store"),
            ];
        });
        return [
            {
                values,
                message: details.join(". ").replaceAll(".. ", ". ") ||
                    "No price or quantity entered",
            },
        ];
    });
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm93LXN0YXR1cy5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3Jvdy1zdGF0dXMudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBTUEsZ0NBbURDO0FBekRELGlDQUFvQztBQUd2QixRQUFBLFlBQVksR0FBRyxhQUFhLENBQUE7QUFHekMsU0FBZ0IsVUFBVSxDQUN4QixJQUFpQixFQUNqQixPQUFnQyxFQUNoQyxNQUFlO0lBRWYsTUFBTSxLQUFLLEdBQUcsSUFBSSxHQUFHLEVBQW1CLENBQUE7SUFDeEMsS0FBSyxNQUFNLEtBQUssSUFBSSxNQUFNLEVBQUUsQ0FBQztRQUMzQixNQUFNLFFBQVEsR0FBRyxLQUFLLENBQUMsR0FBRyxDQUFDLEtBQUssQ0FBQyxHQUFHLENBQUMsSUFBSSxFQUFFLENBQUE7UUFDM0MsSUFDRSxDQUFDLFFBQVEsQ0FBQyxJQUFJLENBQ1osQ0FBQyxLQUFLLEVBQUUsRUFBRSxDQUNSLEtBQUssQ0FBQyxLQUFLLEtBQUssS0FBSyxDQUFDLEtBQUssSUFBSSxLQUFLLENBQUMsT0FBTyxLQUFLLEtBQUssQ0FBQyxPQUFPLENBQ2pFO1lBRUQsUUFBUSxDQUFDLElBQUksQ0FBQyxLQUFLLENBQUMsQ0FBQTtRQUN0QixLQUFLLENBQUMsR0FBRyxDQUFDLEtBQUssQ0FBQyxHQUFHLEVBQUUsUUFBUSxDQUFDLENBQUE7SUFDaEMsQ0FBQztJQUNELE9BQU8sSUFBSSxDQUFDLEtBQUssQ0FBQyxDQUFDLENBQUMsQ0FBQyxPQUFPLENBQUMsQ0FBQyxNQUFNLEVBQUUsRUFBRTtRQUN0QyxJQUFJLE1BQU0sQ0FBQyxLQUFLLENBQUMsQ0FBQyxLQUFLLEVBQUUsRUFBRSxDQUFDLEtBQUssS0FBSyxJQUFJLElBQUksS0FBSyxLQUFLLEVBQUUsQ0FBQztZQUFFLE9BQU8sRUFBRSxDQUFBO1FBQ3RFLE1BQU0sR0FBRyxHQUFHLE9BQU8sTUFBTSxDQUFDLENBQUMsQ0FBQyxLQUFLLFFBQVEsQ0FBQyxDQUFDLENBQUMsTUFBTSxDQUFDLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQyxFQUFFLENBQUE7UUFDMUQsTUFBTSxRQUFRLEdBQUcsS0FBSyxDQUFDLEdBQUcsQ0FBQyxHQUFHLENBQUMsSUFBSSxFQUFFLENBQUE7UUFDckMsTUFBTSxLQUFLLEdBQUcsT0FBTyxDQUFDLEdBQUcsQ0FBQyxHQUFHLENBQUMsQ0FBQTtRQUM5QixNQUFNLFFBQVEsR0FBRyxRQUFRLENBQUMsSUFBSSxDQUFDLENBQUMsS0FBSyxFQUFFLEVBQUUsQ0FBQyxDQUFDLEtBQUssQ0FBQyxLQUFLLENBQUMsQ0FBQTtRQUN2RCxJQUFJLFFBQVEsSUFBSSxDQUFDLEtBQUs7WUFDcEIsT0FBTztnQkFDTDtvQkFDRSxNQUFNO29CQUNOLE9BQU8sRUFDTCxXQUFXLEdBQUcsQ0FBQyxRQUFRLEVBQUUsT0FBTyxJQUFJLHlCQUF5QixDQUFDO2lCQUNqRTthQUNGLENBQUE7UUFDSCxNQUFNLE9BQU8sR0FBSSxDQUFDLE9BQU8sRUFBRSxLQUFLLENBQVcsQ0FBQyxPQUFPLENBQUMsQ0FBQyxLQUFLLEVBQUUsS0FBSyxFQUFFLEVBQUU7WUFDbkUsTUFBTSxLQUFLLEdBQUcsSUFBQSxrQkFBVyxFQUFDLE1BQU0sQ0FBQyxLQUFLLEdBQUcsQ0FBQyxDQUFDLENBQUMsQ0FBQTtZQUM1QyxNQUFNLEtBQUssR0FBRyxLQUFLLEtBQUssT0FBTyxDQUFDLENBQUMsQ0FBQyxPQUFPLENBQUMsQ0FBQyxDQUFDLFVBQVUsQ0FBQTtZQUN0RCxNQUFNLE9BQU8sR0FBRyxRQUFRLENBQUMsSUFBSSxDQUFDLENBQUMsS0FBSyxFQUFFLEVBQUUsQ0FBQyxLQUFLLENBQUMsS0FBSyxLQUFLLEtBQUssQ0FBQyxDQUFBO1lBQy9ELElBQUksT0FBTztnQkFBRSxPQUFPLENBQUMsS0FBSyxHQUFHLFlBQVksR0FBRyxPQUFPLENBQUMsT0FBTyxDQUFDLENBQUE7WUFDNUQsSUFBSSxLQUFLLEtBQUssSUFBSSxJQUFJLEtBQUssS0FBSyxFQUFFO2dCQUFFLE9BQU8sRUFBRSxDQUFBO1lBQzdDLE9BQU87Z0JBQ0wsS0FBSztvQkFDSCxDQUFDLEtBQUssS0FBSyxLQUFLLENBQUMsS0FBSyxDQUFDLENBQUMsQ0FBQyxDQUFDLFNBQVMsQ0FBQyxDQUFDLENBQUMseUJBQXlCLENBQUM7YUFDbkUsQ0FBQTtRQUNILENBQUMsQ0FBQyxDQUFBO1FBQ0YsT0FBTztZQUNMO2dCQUNFLE1BQU07Z0JBQ04sT0FBTyxFQUNMLE9BQU8sQ0FBQyxJQUFJLENBQUMsSUFBSSxDQUFDLENBQUMsVUFBVSxDQUFDLEtBQUssRUFBRSxJQUFJLENBQUM7b0JBQzFDLDhCQUE4QjthQUNqQztTQUNGLENBQUE7SUFDSCxDQUFDLENBQUMsQ0FBQTtBQUNKLENBQUMifQ==