"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.HeaderMismatch = void 0;
exports.cellValue = cellValue;
exports.sheetNumber = sheetNumber;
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
// Only price and stock fields use this conversion. SKUs and headers are literal.
function sheetNumber(value) {
    if (typeof value !== "string")
        return value;
    const text = value.trim();
    if (!/^(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})+,\d{3})(?:\.\d+)?$/.test(text))
        return value;
    const [whole, decimal = ""] = text.replaceAll(",", "").split(".");
    const fraction = decimal.replace(/0+$/, "");
    const normalized = whole.replace(/^0+(?=\d)/, "") + (fraction ? "." + fraction : "");
    const number = Number(normalized);
    // Reject text that would silently round to a different price or quantity.
    return fraction.length <= 100 &&
        number.toFixed(fraction.length) === normalized
        ? number
        : value;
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
        price: sheetNumber(price) ?? null,
        qty: sheetNumber(qty) ?? null,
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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ3JpZC5qcyIsInNvdXJjZVJvb3QiOiIiLCJzb3VyY2VzIjpbIi4uLy4uLy4uLy4uL3NyYy9zeW5jL2dyaWQudHMiXSwibmFtZXMiOltdLCJtYXBwaW5ncyI6Ijs7O0FBY0EsOEJBWUM7QUFHRCxrQ0FtQkM7QUFHRCxvQ0FVQztBQUNELDhCQWVDO0FBRUQsa0NBWUM7QUFFRCx3QkFFQztBQUVELHNDQVFDO0FBekdELHVDQUEwQztBQUMxQyw2Q0FBd0M7QUFheEMsU0FBZ0IsU0FBUyxDQUFDLElBQVc7SUFDbkMsTUFBTSxLQUFLLEdBQUcsSUFBSSxFQUFFLGdCQUFnQixDQUFBO0lBQ3BDLElBQUksQ0FBQyxLQUFLO1FBQUUsT0FBTyxJQUFJLENBQUE7SUFDdkIsSUFBSSxLQUFLLENBQUMsWUFBWSxLQUFLLFNBQVMsSUFBSSxLQUFLLENBQUMsU0FBUyxLQUFLLFNBQVM7UUFDbkUsT0FBTyxFQUFFLE9BQU8sRUFBRSxJQUFJLEVBQUUsQ0FBQTtJQUMxQixJQUNFLENBQUMsTUFBTSxFQUFFLE1BQU0sRUFBRSxXQUFXLEVBQUUsU0FBUyxDQUFDLENBQUMsUUFBUSxDQUMvQyxJQUFJLEVBQUUsZUFBZSxFQUFFLFlBQVksRUFBRSxJQUFJLElBQUksRUFBRSxDQUNoRDtRQUVELE9BQU8sRUFBRSxPQUFPLEVBQUUsSUFBSSxFQUFFLENBQUE7SUFDMUIsT0FBTyxLQUFLLENBQUMsV0FBVyxJQUFJLEtBQUssQ0FBQyxXQUFXLElBQUksSUFBSSxDQUFBO0FBQ3ZELENBQUM7QUFFRCxpRkFBaUY7QUFDakYsU0FBZ0IsV0FBVyxDQUFDLEtBQWM7SUFDeEMsSUFBSSxPQUFPLEtBQUssS0FBSyxRQUFRO1FBQUUsT0FBTyxLQUFLLENBQUE7SUFDM0MsTUFBTSxJQUFJLEdBQUcsS0FBSyxDQUFDLElBQUksRUFBRSxDQUFBO0lBQ3pCLElBQ0UsQ0FBQyxpRUFBaUUsQ0FBQyxJQUFJLENBQ3JFLElBQUksQ0FDTDtRQUVELE9BQU8sS0FBSyxDQUFBO0lBQ2QsTUFBTSxDQUFDLEtBQUssRUFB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