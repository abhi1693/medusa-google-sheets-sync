import type { Intent, Issue } from "./types"
import { Conflict } from "./catalog"

const transient = new Map([
  ["40001", "Concurrent database update"],
  ["40P01", "Database deadlock"],
  ["55P03", "Database lock unavailable"],
  ["ETIMEDOUT", "Store request timed out"],
  ["ECONNRESET", "Store connection reset"],
  ["ECONNREFUSED", "Store connection refused"],
  ["EAI_AGAIN", "Temporary network lookup failure"],
  ["57P03", "Database unavailable"],
])
const legacyInterrupted =
  "Interrupted store write. Verify the native value before submitting a new edit."
export function retryTime(issue: Issue, creating: boolean) {
  if (issue.retryAt !== undefined) return issue.retryAt
  // 0.0.4 saved this generic message when the scheduled job could not
  // open a transaction. Recheck the same edit once against its baseline.
  if (
    issue.message ===
      "Store write failed. Check the worker logs and verify the store value." &&
    (issue.attempts ?? 1) < 4
  )
    return 0
  if (
    !issue.attempts &&
    (issue.message === legacyInterrupted ||
      (creating &&
        issue.message === "Base price mapping is missing or changed."))
  )
    return 0
}
export function interrupted(
  edit: Intent,
  reason = "Interrupted store write"
): Issue {
  const attempts = edit.attempts ?? 1
  if (attempts >= 4)
    return {
      ...edit,
      attempts,
      message:
        reason +
        ". Retry limit reached. Verify the store value before editing again.",
    }
  const minutes = 2 ** (attempts - 1)
  return {
    ...edit,
    attempts,
    retryAt: Date.now() + minutes * 60000,
    message:
      reason +
      ". Will retry after " +
      minutes +
      (minutes === 1 ? " minute." : " minutes."),
  }
}
export function writeIssue(edit: Intent, error: unknown): Issue {
  if (error instanceof Conflict) return { ...edit, message: error.message }
  const code = (error as { code?: string } | null)?.code
  const reason = code && transient.get(code)
  if (reason) return interrupted(edit, reason)
  const safeCode =
    typeof code === "string" && /^[0-9A-Z]{5}$/.test(code) ? code : undefined
  const frame =
    error instanceof Error
      ? error.stack?.match(/\n\s+at ([\w.]+) \(/)?.[1]
      : undefined
  console.error("Google Sheets store write failed", {
    sku: edit.sku,
    field: edit.field,
    code: safeCode,
    frame,
  })
  return {
    ...edit,
    message:
      "Store update could not be verified" +
      (safeCode ? " (" + safeCode + ")" : "") +
      ". Check the worker logs and verify the store value.",
  }
}
