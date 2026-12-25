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
//# sourceMappingURL=data:application/json;base64,eyJ2ZXJzaW9uIjozLCJmaWxlIjoiZ3JpZC5qcyIsInNvdXJjZXMiOlsiLi4vLi4vLi4vLi4vc3JjL3N5bmMvZ3JpZC50cyJdLCJuYW1lcyI6W10sIm1hcHBpbmdzIjoiOzs7Ozs7Ozs7O0FBQUEsdUNBQTBDO0FBQzFDLDZDQUF3QztBQWF4QyxtQkFBMEIsSUFBVztJQUNuQyxNQUFNLEtBQUssR0FBRyxJQUFJLEVBQUUsZ0JBQWdCLENBQUE7SUFDcEMsSUFBSSxDQUFDLEtBQUs7UUFBRSxPQUFPLElBQUksQ0FBQTtJQUN2QixJQUFJLEtBQUssQ0FBQyxZQUFZLEtBQUssU0FBUyxJQUFJLEtBQUssQ0FBQyxTQUFTLEtBQUssU0FBUztRQUNuRSxPQUFPLEVBQUUsT0FBTyxFQUFFLElBQUksRUFBRSxDQUFBO0lBQzFCLElBQ0UsQ0FBQyxNQUFNLEVBQUUsTUFBTSxFQUFFLFdBQVcsRUFBRSxTQUFTLENBQUMsQ0FBQyxRQUFRLENBQy9DLElBQUksRUFBRSxlQUFlLEVBQUUsWUFBWSxFQUFFLElBQUksSUFBSSxFQUFFLENBQ2hEO1FBRUQsT0FBTyxFQUFFLE9BQU8sRUFBRSxJQUFJLEVBQUUsQ0FBQTtJQUMxQixPQUFPLEtBQUssQ0FBQyxXQUFXLElBQUksS0FBSyxDQUFDLFdBQVcsSUFBSSxJQUFJLENBQUE7QUFDdkQsQ0FBQztBQUVELGlGQUFpRjtBQUNqRixxQkFBNEIsS0FBYztJQUN4QyxJQUFJLE9BQU8sS0FBSyxLQUFLLFFBQVE7UUFBRSxPQUFPLEtBQUssQ0FBQTtJQUMzQyxNQUFNLElBQUksR0FBRyxLQUFLLENBQUMsSUFBSSxFQUFFLENBQUE7SUFDekIsSUFDRSxDQUFDLGlFQUFpRSxDQUFDLElBQUksQ0FDckUsSUFBSSxDQUNMO1FBRUQsT0FBTyxLQUFLLENBQUE7SUFDZCxNQUFNLENBQUMsS0FBSyxFQUFFLE9BQU8sR0FBRyxFQUFFLENBQUMsR0FBRyxJQUFJLENBQUMsVUFBVSxDQUFDLEdBQUcsRUFBRSxFQUFFLENBQUMsQ0FBQyxLQUFLLENBQUMsR0FBRyxDQUFDLENBQUE7SUFDakUsTUFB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