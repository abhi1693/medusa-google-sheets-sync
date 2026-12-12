"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.HeaderMismatch = void 0;
exports.cellValue = cellValue;
exports.checkHeaders = checkHeaders;
exports.parseGrid = parseGrid;
exports.validNumber = validNumber;
exports.digest = digest;
exports.duplicateSkus = duplicateSkus;
const columns_1 = require("./columns");
const node_crypto_1 = require("node:crypto");
function cellValue(cell) {
    const value = cell?.userEnteredValue;
    if (!value)
        return null;
    if (value.formulaValue !== undefined || value.boolValue !== undefined)
        return { invalid: true };
    if (["DATE", "TIME", "DATE_TIME", "PERCENT"].includes(cell?.effectiveFormat?.numberFormat?.type || ""))
        return { invalid: true };
    return value.stringValue ?? value.numberValue ?? null;
}
class HeaderMismatch extends Error {
}
exports.HeaderMismatch = HeaderMismatch;
function checkHeaders(row, headers, columns = columns_1.defaultColumns) {
    const mismatched = headers.findIndex((header, i) => row[i] !== header);
    if (mismatched >= 0)
        throw new HeaderMismatch(`Expected “${headers[mismatched]}” in ${columns[mismatched]}1. Check the column mapping in Sync settings.`);
}
function parseGrid(grid, headers, columns = columns_1.defaultColumns) {
    if (!grid.length)
        return [];
    checkHeaders(grid[0], headers, columns);
    return grid
        .slice(1)
        .filter((row) => row.some((value) => value !== null && value !== ""))
        .map(([sku, price, qty]) => ({
        sku: typeof sku === "string" ? sku : "",
        price: price ?? null,
        qty: qty ?? null,
    }));
}
function validNumber(field, value, digits = 2) {
    if (typeof value !== "number" || !Number.isFinite(value))
        return false;
    if (field === "qty")
        return Number.isSafeInteger(value) && value >= 0;
    return (value > 0 &&
        Number.isSafeInteger(Math.round(value * 10 ** digits)) &&
        Number(value.toFixed(digits)) === value);
}
function digest(grid) {
    return (0, node_crypto_1.createHash)("sha256").update(JSON.stringify(grid)).digest("hex");
}
function duplicateSkus(rows) {
    const seen = new Set();
    const duplicates = new Set();
    for (const { sku } of rows) {
        if (seen.has(sku))
            duplicates.add(sku);
        seen.add(sku);
    }
    return duplicates;
}
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ3JpZC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2dyaWQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBY0EsOEJBWUM7QUFHRCxvQ0FVQztBQUNELDhCQWVDO0FBRUQsa0NBWUM7QUFFRCx3QkFFQztBQUVELHNDQVFDO0FBbkZELHVDQUEwQztBQUMxQyw2Q0FBd0M7QUFheEMsU0FBZ0IsU0FBUyxDQUFDLElBQVc7SUFDbkMsTUFBTSxLQUFLLEdBQUcsSUFBSSxFQUFFLGdCQUFnQixDQUFBO0lBQ3BDLElBQUksQ0FBQyxLQUFLO1FBQUUsT0FBTyxJQUFJLENBQUE7SUFDdkIsSUFBSSxLQUFLLENBQUMsWUFBWSxLQUFLLFNBQVMsSUFBSSxLQUFLLENBQUMsU0FBUyxLQUFLLFNBQVM7UUFDbkUsT0FBTyxFQUFFLE9BQU8sRUFBRSxJQUFJLEVBQUUsQ0FBQTtJQUMxQixJQUNFLENBQUMsTUFBTSxFQUFFLE1BQU0sRUFBRSxXQUFXLEVBQUUsU0FBUyxDQUFDLENBQUMsUUFBUSxDQUMvQyxJQUFJLEVBQUUsZUFBZSxFQUFFLFlBQVksRUFBRSxJQUFJLElBQUksRUFBRSxDQUNoRDtRQUVELE9BQU8sRUFBRSxPQUFPLEVBQUUsSUFBSSxFQUFFLENBQUE7SUFDMUIsT0FBTyxLQUFLLENBQUMsV0FBVyxJQUFJLEtBQUssQ0FBQyxXQUFXLElBQUksSUFBSSxDQUFBO0FBQ3ZELENBQUM7QUFFRCxNQUFhLGNBQWUsU0FBUSxLQUFLO0NBQUc7QUFBNUMsd0NBQTRDO0FBQzVDLFNBQWdCLFlBQVksQ0FDMUIsR0FBYyxFQUNkLE9BQWlCLEVBQ2pCLE9BQU8sR0FBRyx3QkFBYztJQUV4QixNQUFNLFVBQVUsR0FBRyxPQUFPLENBQUMsU0FBUyxDQUFDLENBQUMsTUFBTSxFQUFFLENBQUMsRUFBRSxFQUFFLENBQUMsR0FBRyxDQUFDLENBQUMsQ0FBQyxLQUFLLE1BQU0sQ0FBQyxDQUFBO0lBQ3RFLElBQUksVUFBVSxJQUFJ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