import { sheetNumber } from "./grid"
import type { CatalogRow, Issue } from "./types"

export const statusHeader = "Sync status"
export type RowReport = { values: unknown[]; message: string }

export function rowReports(
  grid: unknown[][],
  catalog: Map<string, CatalogRow>,
  issues: Issue[]
): RowReport[] {
  const bySku = new Map<string, Issue[]>()
  for (const issue of issues) {
    const existing = bySku.get(issue.sku) || []
    if (
      !existing.some(
        (other) =>
          other.field === issue.field && other.message === issue.message
      )
    )
      existing.push(issue)
    bySku.set(issue.sku, existing)
  }
  return grid.slice(1).flatMap((values) => {
    if (values.every((value) => value === null || value === "")) return []
    const sku = typeof values[0] === "string" ? values[0] : ""
    const problems = bySku.get(sku) || []
    const store = catalog.get(sku)
    const rowError = problems.find((issue) => !issue.field)
    if (rowError || !store)
      return [
        {
          values,
          message:
            "Failed — " + (rowError?.message ?? "Unknown or missing SKU."),
        },
      ]
    const details = (["price", "qty"] as const).flatMap((field, index) => {
      const value = sheetNumber(values[index + 1])
      const label = field === "price" ? "Price" : "Quantity"
      const problem = problems.find((issue) => issue.field === field)
      if (problem) return [label + " failed — " + problem.message]
      if (value === null || value === "") return []
      return [
        label +
          (value === store[field] ? " synced" : " differs from the store"),
      ]
    })
    return [
      {
        values,
        message:
          details.join(". ").replaceAll(".. ", ". ") ||
          "No price or quantity entered",
      },
    ]
  })
}
