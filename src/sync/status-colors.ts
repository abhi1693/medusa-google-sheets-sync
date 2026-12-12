import { columnLetter } from "./columns"

type ExistingRule = {
  booleanRule?: { condition?: { values?: { userEnteredValue?: string }[] } }
  ranges?: {
    startColumnIndex?: number
    endColumnIndex?: number
    startRowIndex?: number
  }[]
}
const marker = 'N("medusa-google-sheets-sync:colors:v1")=0'
const green = { red: 0.81, green: 0.95, blue: 0.85 }
const amber = { red: 1, green: 0.93, blue: 0.72 }
const red = { red: 1, green: 0.82, blue: 0.82 }

// Mark each custom formula so switching this option off or remapping a
// column only removes rules created by the plugin.
export function statusColorRequests(
  sheetId: number,
  indexes: number[],
  status: number,
  enabled: boolean,
  existing: ExistingRule[] = []
): unknown[] {
  const message = "$" + columnLetter(status) + "2"
  const match = (pattern: string) =>
    "REGEXMATCH(" + message + ',"' + pattern + '")'
  const rules: { column: number; formula: string; color: typeof green }[] = []
  function add(column: number, color: typeof green, condition: string) {
    const ref = "$" + columnLetter(column) + "2"
    rules.push({
      column,
      color,
      formula: "=AND(" + marker + ",LEN(" + ref + ")>0," + condition + ")",
    })
  }
  if (enabled) {
    for (const [label, column] of [
      ["Price", indexes[1]],
      ["Quantity", indexes[2]],
    ] as const) {
      add(column, red, match("^Failed|" + label + " failed"))
      add(column, amber, match("^Pending sync|" + label + " differs"))
      add(column, green, match("^Exported to sheet|" + label + " synced"))
    }
    const failed = match("(?i)failed")
    const synced = match(" synced|^Exported to sheet")
    add(
      status,
      amber,
      "OR(" +
        match("^Pending sync| differs") +
        ",AND(" +
        failed +
        "," +
        synced +
        "))"
    )
    add(status, red, failed)
    add(status, green, synced)
  }
  const owned = existing.flatMap((rule, index) => {
    const formula = rule.booleanRule?.condition?.values?.[0]?.userEnteredValue
    return formula?.startsWith("=AND(" + marker + ",")
      ? [{ index, formula, range: rule.ranges?.[0] }]
      : []
  })
  if (
    owned.length === rules.length &&
    owned.every(
      ({ formula, range }, i) =>
        formula === rules[i].formula &&
        (range?.startColumnIndex ?? 0) === rules[i].column &&
        range?.endColumnIndex === rules[i].column + 1 &&
        range.startRowIndex === 1
    )
  )
    return []
  return [
    ...owned.reverse().map(({ index }) => ({
      deleteConditionalFormatRule: { sheetId, index },
    })),
    ...rules.map(({ column, formula, color }, index) => ({
      addConditionalFormatRule: {
        index,
        rule: {
          ranges: [
            {
              sheetId,
              startRowIndex: 1,
              startColumnIndex: column,
              endColumnIndex: column + 1,
            },
          ],
          booleanRule: {
            condition: {
              type: "CUSTOM_FORMULA",
              values: [{ userEnteredValue: formula }],
            },
            format: { backgroundColor: color },
          },
        },
      },
    })),
  ]
}
