import { defaultColumns } from "./columns"
import { createHash } from "node:crypto"
import type { Field, SheetRow } from "./types"

export interface Cell {
  userEnteredValue?: {
    numberValue?: number
    stringValue?: string
    formulaValue?: string
    boolValue?: boolean
  }
  effectiveFormat?: { numberFormat?: { type?: string } }
}

export function cellValue(cell?: Cell): unknown {
  const value = cell?.userEnteredValue
  if (!value) return null
  if (value.formulaValue !== undefined || value.boolValue !== undefined)
    return { invalid: true }
  if (
    ["DATE", "TIME", "DATE_TIME", "PERCENT"].includes(
      cell?.effectiveFormat?.numberFormat?.type || ""
    )
  )
    return { invalid: true }
  return value.stringValue ?? value.numberValue ?? null
}

// Only price and stock fields use this conversion. SKUs and headers are literal.
export function sheetNumber(value: unknown): unknown {
  if (typeof value !== "string") return value
  const text = value.trim()
  if (
    !/^(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})+,\d{3})(?:\.\d+)?$/.test(
      text
    )
  )
    return value
  const [whole, decimal = ""] = text.replaceAll(",", "").split(".")
  const fraction = decimal.replace(/0+$/, "")
  const normalized =
    whole.replace(/^0+(?=\d)/, "") + (fraction ? "." + fraction : "")
  const number = Number(normalized)
  // Reject text that would silently round to a different price or quantity.
  return fraction.length <= 100 &&
    number.toFixed(fraction.length) === normalized
    ? number
    : value
}

export class HeaderMismatch extends Error {}
export function checkHeaders(
  row: unknown[],
  headers: string[],
  columns = defaultColumns
) {
  const mismatched = headers.findIndex((header, i) => row[i] !== header)
  if (mismatched >= 0)
    throw new HeaderMismatch(
      `Expected “${headers[mismatched]}” in ${columns[mismatched]}1. Check the column mapping in Sync settings.`
    )
}
export function parseGrid(
  grid: unknown[][],
  headers: string[],
  columns = defaultColumns
): SheetRow[] {
  if (!grid.length) return []
  checkHeaders(grid[0], headers, columns)
  return grid
    .slice(1)
    .filter((row) => row.some((value) => value !== null && value !== ""))
    .map(([sku, price, qty]) => ({
      sku: typeof sku === "string" ? sku : "",
      price: sheetNumber(price) ?? null,
      qty: sheetNumber(qty) ?? null,
    }))
}

export function validNumber(
  field: Field,
  value: unknown,
  digits = 2
): value is number {
  if (typeof value !== "number" || !Number.isFinite(value)) return false
  if (field === "qty") return Number.isSafeInteger(value) && value >= 0
  return (
    value > 0 &&
    Number.isSafeInteger(Math.round(value * 10 ** digits)) &&
    Number(value.toFixed(digits)) === value
  )
}

export function digest(grid: unknown[][]) {
  return createHash("sha256").update(JSON.stringify(grid)).digest("hex")
}

export function duplicateSkus(rows: { sku: string }[]) {
  const seen = new Set<string>()
  const duplicates = new Set<string>()
  for (const { sku } of rows) {
    if (seen.has(sku)) duplicates.add(sku)
    seen.add(sku)
  }
  return duplicates
}
