export type SheetColumns = [string, string, string]
export const defaultColumns: SheetColumns = ["A", "B", "C"]

export function parseColumns(input: unknown): SheetColumns {
  if (!Array.isArray(input) || input.length !== 3)
    throw new Error("Choose a column for SKU, price and quantity.")
  const letters = input.map((value) =>
    typeof value === "string" ? value.trim().toUpperCase() : ""
  )
  if (letters.some((value) => !/^[A-Z]{1,3}$/.test(value)))
    throw new Error("Enter a column letter from A to ZZZ for each field.")
  if (new Set(letters).size !== 3)
    throw new Error("Choose a different column for each field.")
  return [letters[0], letters[1], letters[2]]
}

export function columnIndex(letters: string) {
  let number = 0
  for (const letter of letters) number = number * 26 + letter.charCodeAt(0) - 64
  return number - 1
}

export interface WorksheetColumn {
  letter: string
  header: string
}

export function columnLetter(index: number) {
  let letter = ""
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26))
    letter = String.fromCharCode(65 + ((n - 1) % 26)) + letter
  return letter
}
