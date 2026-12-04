import { createHmac, timingSafeEqual } from "node:crypto"
import type { SyncSettings } from "./types"
export function verifyNotification(
  config: SyncSettings,
  body: unknown,
  signature: string | undefined,
  now = Date.now()
): string | null {
  if (
    !body ||
    typeof body !== "object" ||
    !config.webhookSecret ||
    config.webhookSecret.length < 32 ||
    !signature ||
    !/^[a-f0-9]{64}$/.test(signature)
  )
    return null
  const { spreadsheetId, sheetId, time, id } = body as Record<string, unknown>
  if (
    spreadsheetId !== config.spreadsheetId ||
    sheetId !== config.sheetId ||
    typeof time !== "number" ||
    !Number.isSafeInteger(time) ||
    Math.abs(now - time) > 300000 ||
    typeof id !== "string" ||
    !/^[0-9a-f-]{36}$/.test(id)
  )
    return null
  const expected = createHmac("sha256", config.webhookSecret)
    .update([spreadsheetId, sheetId, time, id].join("\n"))
    .digest()
  return timingSafeEqual(expected, Buffer.from(signature, "hex")) ? id : null
}
