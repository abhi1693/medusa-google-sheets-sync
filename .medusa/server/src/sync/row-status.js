"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.statusHeader = void 0;
exports.rowReports = rowReports;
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
            const value = values[index + 1];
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
            { values, message: details.join(". ") || "No price or quantity entered" },
        ];
    });
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoicm93LXN0YXR1cy5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL3Jvdy1zdGF0dXMudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBS0EsZ0NBOENDO0FBakRZLFFBQUEsWUFBWSxHQUFHLGFBQWEsQ0FBQTtBQUd6QyxTQUFnQixVQUFVLENBQ3hCLElBQWlCLEVBQ2pCLE9BQWdDLEVBQ2hDLE1BQWU7SUFFZixNQUFNLEtBQUssR0FBRyxJQUFJLEdBQUcsRUFBbUIsQ0FBQTtJQUN4QyxLQUFLLE1BQU0sS0FBSyxJQUFJLE1BQU0sRUFBRSxDQUFDO1FBQzNCLE1BQU0sUUFBUSxHQUFHLEtBQUssQ0FBQyxHQUFHLENBQUMsS0FBSyxDQUFDLEdBQUcsQ0FBQyxJQUFJLEVBQUUsQ0FBQTtRQUMzQyxJQUNFLENBQUMsUUFBUSxDQUFDLElBQUksQ0FDWixDQUFDLEtBQUssRUFBRSxFQUFFLENBQ1IsS0FBSyxDQUFDLEtBQUssS0FBSyxLQUFLLENBQUMsS0FBSyxJQUFJLEtBQUssQ0FBQyxPQUFPLEtBQUssS0FBSyxDQUFDLE9BQU8sQ0FDakU7WUFFRCxRQUFRLENBQUMsSUFBSSxDQUFDLEtBQUssQ0FBQyxDQUFBO1FBQ3RCLEtBQUssQ0FBQyxHQUFHLENBQUMsS0FBSyxDQUFDLEdBQUcsRUFBRSxRQUFRLENBQUMsQ0FBQTtJQUNoQyxDQUFDO0lBQ0QsT0FBTyxJQUFJLENBQUMsS0FBSyxDQUFDLENBQUMsQ0FBQyxDQUFDLE9BQU8sQ0FBQyxDQUFDLE1BQU0sRUFBRSxFQUFFO1FBQ3RDLElBQUksTUFBTSxDQUFDLEtBQUssQ0FBQyxDQUFDLEtBQUssRUFBRSxFQUFFLENBQUMsS0FBSyxLQUFLLElBQUksSUFBSSxLQUFLLEtBQUssRUFBRSxDQUFDO1lBQUUsT0FBTyxFQUFFLENBQUE7UUFDdEUsTUFBTSxHQUFHLEdBQUcsT0FBTyxNQUFNLENBQUMsQ0FBQyxDQUFDLEtBQUssUUFBUSxDQUFDLENBQUMsQ0FBQyxNQUFNLENBQUMsQ0FBQyxDQUFDLENBQUMsQ0FBQyxDQUFDLEVBQUUsQ0FBQTtRQUMxRCxNQUFNLFFBQVEsR0FBRyxLQUFLLENBQUMsR0FBRyxDQUFDLEdBQUcsQ0FBQyxJQUFJLEVBQUUsQ0FBQTtRQUNyQyxNQUFNLEtBQUssR0FBRyxPQUFPLENBQUMsR0FBRyxDQUFDLEdBQUcsQ0FBQyxDQUFBO1FBQzlCLE1BQU0sUUFBUSxHQUFHLFFBQVEsQ0FBQyxJQUFJLENBQUMsQ0FBQyxLQUFLLEVBQUUsRUFBRSxDQUFDLENBQUMsS0FBSyxDQUFDLEtBQUssQ0FBQyxDQUFBO1FBQ3ZELElBQUksUUFBUSxJQUFJLENBQUMsS0FBSztZQUNwQixPQUFPO2dCQUNMO29CQUNFLE1BQU07b0JBQ04sT0FBTyxFQUNMLFdBQVcsR0FBRyxDQUFDLFFBQVEsRUFBRSxPQUFPLElBQUkseUJBQXlCLENBQUM7aUJBQ2pFO2FBQ0YsQ0FBQTtRQUNILE1BQU0sT0FBTyxHQUFJLENBQUMsT0FBTyxFQUFFLEtBQUssQ0FBVyxDQUFDLE9BQU8sQ0FBQyxDQUFDLEtBQUssRUFBRSxLQUFLLEVBQUUsRUFBRTtZQUNuRSxNQUFNLEtBQUssR0FBRyxNQUFNLENBQUMsS0FBSyxHQUFHLENBQUMsQ0FBQyxDQUFBO1lBQy9CLE1BQU0sS0FBSyxHQUFHLEtBQUssS0FBSyxPQUFPLENBQUMsQ0FBQyxDQUFDLE9BQU8sQ0FBQyxDQUFDLENBQUMsVUFBVSxDQUFBO1lBQ3RELE1BQU0sT0FBTyxHQUFHLFFBQVEsQ0FBQyxJQUFJLENBQUMsQ0FBQyxLQUFLLEVBQUUsRUFBRSxDQUFDLEtBQUssQ0FBQyxLQUFLLEtBQUssS0FBSyxDQUFDLENBQUE7WUFDL0QsSUFBSSxPQUFPO2dCQUFFLE9BQU8sQ0FBQyxLQUFLLEdBQUcsWUFBWSxHQUFHLE9BQU8sQ0FBQyxPQUFPLENBQUMsQ0FBQTtZQUM1RCxJQUFJLEtBQUssS0FBSyxJQUFJLElBQUksS0FBSyxLQUFLLEVBQUU7Z0JBQUUsT0FBTyxFQUFFLENBQUE7WUFDN0MsT0FBTztnQkFDTCxLQUFLO29CQUNILENBQUMsS0FBSyxLQUFLLEtBQUssQ0FBQyxLQUFLLENBQUMsQ0FBQyxDQUFDLENBQUMsU0FBUyxDQUFDLENBQUMsQ0FBQyx5QkFBeUIsQ0FBQzthQUNuRSxDQUFBO1FBQ0gsQ0FBQyxDQUFDLENBQUE7UUFDRixPQUFPO1lBQ0wsRUFBRSxNQUFNLEVBQUUsT0FBTyxFQUFFLE9BQU8sQ0FBQyxJQUFJLENBQUMsSUFBSSxDQUFDLElBQUksOEJBQThCLEVBQUU7U0FDMUUsQ0FBQTtJQUNILENBQUMsQ0FBQyxDQUFBO0FBQ0osQ0FBQyJ9