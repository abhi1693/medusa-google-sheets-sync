import {
  createCipheriv,
  createDecipheriv,
  createPrivateKey,
  hkdfSync,
  randomBytes,
  randomUUID,
  createHash,
} from "node:crypto"
import { readFile } from "node:fs/promises"
import type {
  ICurrencyModuleService,
  ILockingModule,
  IStockLocationService,
  MedusaContainer,
} from "@medusajs/framework/types"
import { Modules } from "@medusajs/framework/utils"
import type SheetSyncService from "../modules/google-sheets-sync/service"
import type { SyncOptions, SyncState } from "./types"
import { Workbook, WorkbookUnavailable } from "./google"

export const moduleFor = (scope: MedusaContainer) =>
  scope.resolve<SheetSyncService>("googleSheetsSync")
export class SettingsError extends Error {
  constructor(
    message: string,
    readonly status = 400
  ) {
    super(message)
  }
}
type Credentials = { client_email: string; private_key: string }
interface Stored {
  spreadsheetId?: string
  sheetId?: number
  locationId?: string
  currencyCode?: string
  twoWay?: boolean
  automatic?: boolean
  credential?: string
  webhook?: string
  verifiedAt?: string
  tabName?: string
  generation?: string
}
function encryptionKey() {
  const root = process.env.JWT_SECRET
  if (!root || root.length < 32)
    throw new SettingsError(
      "Configure a stable server JWT secret before saving secrets.",
      503
    )
  return Buffer.from(
    hkdfSync("sha256", root, "medusa-google-sheets-sync", "settings-v1", 32)
  )
}
function seal(value: string) {
  const iv = randomBytes(12)
  const cipher = createCipheriv("aes-256-gcm", encryptionKey(), iv)
  const data = Buffer.concat([cipher.update(value, "utf8"), cipher.final()])
  return [iv, cipher.getAuthTag(), data]
    .map((b) => b.toString("base64"))
    .join(".")
}
function open(value: string) {
  const [iv, tag, data] = value.split(".").map((s) => Buffer.from(s, "base64"))
  const cipher = createDecipheriv("aes-256-gcm", encryptionKey(), iv)
  cipher.setAuthTag(tag)
  return Buffer.concat([cipher.update(data), cipher.final()]).toString("utf8")
}
export function parseAccount(value: unknown): Credentials {
  try {
    if (typeof value !== "string" || value.length > 32768) throw Error()
    const { type, client_email, private_key } = JSON.parse(value)
    if (
      type !== "service_account" ||
      typeof client_email !== "string" ||
      !/^[^@\s]+@[^@\s]+$/.test(client_email) ||
      typeof private_key !== "string" ||
      createPrivateKey(private_key).asymmetricKeyType !== "rsa"
    )
      throw Error()
    return { client_email, private_key }
  } catch {
    throw new SettingsError("Choose a valid Google service-account JSON key.")
  }
}
export function bindingId(config: SyncOptions, generation?: string) {
  const key = [
    config.spreadsheetId,
    config.sheetId,
    config.locationId,
    config.currencyCode,
  ]
  return createHash("sha256")
    .update(JSON.stringify(generation ? [...key, generation] : key))
    .digest("hex")
}
export async function runtime(scope: MedusaContainer) {
  const service = moduleFor(scope)
  const [record] = await service.listSheetSyncConfigurations({ id: "default" })
  const saved = (record?.data || {}) as Stored
  const defaults = service.config
  const config: SyncOptions = {
    ...defaults,
    spreadsheetId: saved.spreadsheetId ?? defaults.spreadsheetId ?? "",
    sheetId: saved.sheetId ?? defaults.sheetId ?? 0,
    locationId: saved.locationId ?? defaults.locationId ?? "",
    currencyCode: saved.currencyCode ?? defaults.currencyCode ?? "inr",
    twoWay: saved.twoWay ?? defaults.twoWay ?? true,
    automatic: saved.automatic ?? defaults.automatic ?? true,
    webhookSecret: saved.webhook
      ? open(saved.webhook)
      : defaults.webhookSecret || "",
  }
  const credentials: Credentials | undefined = saved.credential
    ? JSON.parse(open(saved.credential))
    : undefined
  return {
    config,
    service,
    saved,
    credentials,
    revision: record?.revision || 0,
    id: bindingId(config, saved.generation),
  }
}
type Runtime = Awaited<ReturnType<typeof runtime>>
export const isConfigured = (config: SyncOptions) =>
  !!config.spreadsheetId && !!config.locationId
export function locked<T>(scope: MedusaContainer, work: () => Promise<T>) {
  return scope
    .resolve<ILockingModule>(Modules.LOCKING)
    .execute("google-sheets-sync:configuration", work, {
      provider: moduleFor(scope).config.lockProvider,
      timeout: 10,
    })
}
async function accountEmail(credentials?: Credentials) {
  if (credentials) return credentials.client_email
  if (process.env.GOOGLE_APPLICATION_CREDENTIALS) {
    try {
      const data = JSON.parse(
        await readFile(process.env.GOOGLE_APPLICATION_CREDENTIALS, "utf8")
      )
      if (
        data.type === "service_account" &&
        typeof data.client_email === "string"
      )
        return data.client_email
    } catch {
      /* A missing mounted credential can be replaced in Admin. */
    }
  }
  return null
}
export async function readSettings(scope: MedusaContainer) {
  const { config, revision, saved, credentials, service, id } =
    await runtime(scope)
  const locationService = scope.resolve<IStockLocationService>(
    Modules.STOCK_LOCATION
  )
  const [locations, [enrollment]] = await Promise.all([
    locationService.listStockLocations(
      {},
      { select: ["id", "name"], take: null, order: { name: "ASC" } }
    ),
    service.listSheetSyncStates({ id }),
  ])
  return {
    revision,
    spreadsheetId: config.spreadsheetId,
    sheetId: config.sheetId,
    locationId: config.locationId,
    currencyCode: config.currencyCode,
    twoWay: config.twoWay,
    automatic: config.automatic,
    serviceAccountEmail: await accountEmail(credentials),
    credentialSource: credentials ? "Admin" : "Server",
    webhookConfigured: !!config.webhookSecret,
    verifiedAt: saved.verifiedAt || null,
    tabName: saved.tabName || null,
    locations: locations.map(({ id, name }) => ({ id, name })),
    headers:
      config.headers ||
      (enrollment?.data as unknown as SyncState | undefined)?.headers ||
      null,
  }
}
function stringField(data: Record<string, unknown>, key: string) {
  if (typeof data[key] !== "string")
    throw new SettingsError("Invalid " + key + ".")
  return (data[key] as string).trim()
}
async function connectionInput(state: Runtime, input: Record<string, unknown>) {
  const spreadsheetId = stringField(input, "spreadsheetId")
  const sheetId = input.sheetId
  if (
    !/^[\w-]{1,180}$/.test(spreadsheetId) ||
    typeof sheetId !== "number" ||
    !Number.isSafeInteger(sheetId) ||
    sheetId < 0 ||
    sheetId > 2147483647
  )
    throw new SettingsError("Enter a valid spreadsheet ID and numeric tab ID.")
  const replacement =
    input.serviceAccountJson === undefined || input.serviceAccountJson === ""
      ? undefined
      : parseAccount(input.serviceAccountJson)
  let webhook: string | undefined
  if (input.webhookSecret !== undefined && input.webhookSecret !== "") {
    webhook = stringField(input, "webhookSecret")
    if (webhook.length < 32 || webhook.length > 1024)
      throw new SettingsError(
        "Use a webhook secret between 32 and 1024 characters."
      )
  }
  const book = new Workbook(
    { spreadsheetId, sheetId, headers: ["SKU", "Price", "Qty"] },
    replacement || state.credentials
  )
  let tabName: string
  try {
    tabName = await book.verifyAccess()
  } catch (error) {
    if (error instanceof WorkbookUnavailable)
      throw new SettingsError(error.message, 422)
    throw new SettingsError(
      "Google could not verify this tab. Check its ID, enable the Sheets API and share the workbook with the service account as Editor.",
      422
    )
  }
  return {
    spreadsheetId,
    sheetId,
    tabName,
    verifiedAt: new Date().toISOString(),
    ...(replacement ? { credential: seal(JSON.stringify(replacement)) } : {}),
    ...(webhook ? { webhook: seal(webhook) } : {}),
  }
}
async function syncInput(
  scope: MedusaContainer,
  input: Record<string, unknown>
) {
  const locationId = stringField(input, "locationId"),
    currencyCode = stringField(input, "currencyCode").toLowerCase()
  if (
    !locationId ||
    !/^[a-z]{3}$/.test(currencyCode) ||
    typeof input.twoWay !== "boolean" ||
    typeof input.automatic !== "boolean"
  )
    throw new SettingsError("Select a location, currency and sync mode.")
  const [locations, currencies] = await Promise.all([
    scope
      .resolve<IStockLocationService>(Modules.STOCK_LOCATION)
      .listStockLocations({ id: locationId }, { take: 1 }),
    scope
      .resolve<ICurrencyModuleService>(Modules.CURRENCY)
      .listCurrencies({ code: [currencyCode] }, { take: 1 }),
  ])
  if (!locations.length || !currencies.length)
    throw new SettingsError(
      "Select an existing stock location and Medusa currency."
    )
  return {
    locationId,
    currencyCode,
    twoWay: input.twoWay,
    automatic: input.automatic,
  }
}
export async function changeSettings(
  scope: MedusaContainer,
  body: unknown,
  verifyOnly = false
) {
  if (!body || typeof body !== "object" || Array.isArray(body))
    throw new SettingsError("Invalid settings.")
  const input = body as Record<string, unknown>
  return locked(scope, async () => {
    const state = await runtime(scope)
    if (input.revision !== state.revision)
      throw new SettingsError(
        "Settings changed since you opened this form. Reload the settings and try again.",
        409
      )
    if (
      input.section !== "connection" &&
      (verifyOnly || input.section !== "sync")
    )
      throw new SettingsError("Unknown settings section.")
    const edits =
      input.section === "connection"
        ? await connectionInput(state, input)
        : await syncInput(scope, input)
    if (verifyOnly)
      return {
        verified: true,
        tabName: "tabName" in edits ? edits.tabName : null,
        verifiedAt: "verifiedAt" in edits ? edits.verifiedAt : null,
      }
    const saved: Stored = { ...state.saved, ...edits }
    if (bindingId({ ...state.config, ...edits }) !== bindingId(state.config)) {
      const [row] = await state.service.listSheetSyncStates({ id: state.id })
      const previous = row?.data as unknown as SyncState | undefined
      const [receipt] = await state.service.listSheetSyncEdits(
        { binding: state.id },
        { take: 1, select: ["id"] }
      )
      if (
        previous?.intent ||
        previous?.exportPlan ||
        previous?.sheetPlan ||
        receipt
      )
        throw new SettingsError(
          "Finish the pending sync before changing its destination.",
          409
        )
      saved.generation = randomUUID()
    }
    const record = {
      id: "default",
      data: { ...saved },
      revision: state.revision + 1,
    }
    if (state.revision)
      await state.service.updateSheetSyncConfigurations(record)
    else await state.service.createSheetSyncConfigurations(record)
    return { saved: true, revision: record.revision }
  })
}
