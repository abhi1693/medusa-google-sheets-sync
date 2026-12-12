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
// Older checkpoints predate the structured flag. Only recognize known
// write failures, never validation, mapping or reservation conflicts.
export function canRetryWrite(issue: Issue) {
  return (
    issue.retryableWrite === true ||
    issue.retryAt !== undefined ||
    /^(Store update could not be verified(?: \([A-Z0-9]{5}\))?\.|Store write failed\.|Interrupted store write\.)/.test(
      issue.message
    ) ||
    issue.message.endsWith(
      ". Retry limit reached. Verify the store value before editing again."
    )
  )
}

export function interrupted(
  edit: Intent,
  reason = "Interrupted store write"
): Issue {
  const attempts = edit.attempts ?? 1
  if (attempts >= 4)
    return {
      ...edit,
      retryableWrite: true,
      attempts,
      message:
        reason +
        ". Retry limit reached. Verify the store value before editing again.",
    }
  const minutes = 2 ** (attempts - 1)
  return {
    ...edit,
    retryableWrite: true,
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
    retryableWrite: true,
    message:
      "Store update could not be verified" +
      (safeCode ? " (" + safeCode + ")" : "") +
      ". Check the worker logs and verify the store value.",
  }
}
