import {
  consent,
  oauthClient,
  oauthEnabled,
  type GoogleCredential,
} from "./oauth"
import {
  defaultColumns,
  parseColumns,
  type SheetColumns,
  type WorksheetColumn,
} from "./columns"
import {
  createCipheriv,
  createDecipheriv,
  createPrivateKey,
  hkdfSync,
  randomBytes,
  randomUUID,
  createHash,
} from "node:crypto"
import type {
  ICurrencyModuleService,
  ILockingModule,
  IStockLocationService,
  MedusaContainer,
} from "@medusajs/framework/types"
import { Modules } from "@medusajs/framework/utils"
import type SheetSyncService from "../modules/google-sheets-sync/service"
import type { SyncSettings, SyncState } from "./types"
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
  serialColumn?: WorksheetColumn | null
  statusColumn?: WorksheetColumn | null
  pendingConsent?: string | null
  columnHeaders?: SheetColumns | null
  columns?: SheetColumns
  spreadsheetId?: string
  sheetId?: number
  locationId?: string
  currencyCode?: string
  removeBlankRows?: boolean
  colorSyncStatus?: boolean
  sortBySku?: boolean
  twoWay?: boolean
  automatic?: boolean
  credential?: string | null
  webhook?: string
  verifiedAt?: string | null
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
export function bindingId(
  config: Pick<
    SyncSettings,
    "spreadsheetId" | "sheetId" | "currencyCode" | "locationId"
  >,
  generation?: string
) {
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
  const config: SyncSettings = {
    serialColumn: saved.serialColumn ?? null,
    statusColumn: saved.statusColumn ?? null,
    columns: saved.columns ?? defaultColumns,
    columnHeaders: saved.columnHeaders ?? undefined,
    spreadsheetId: saved.spreadsheetId ?? "",
    sheetId: saved.sheetId ?? 0,
    locationId: saved.locationId ?? "",
    currencyCode: saved.currencyCode ?? "inr",
    removeBlankRows: saved.removeBlankRows === true,
    colorSyncStatus: saved.colorSyncStatus === true,
    sortBySku: saved.sortBySku === true,
    twoWay: saved.twoWay ?? true,
    automatic: saved.automatic ?? true,
    webhookSecret: saved.webhook ? open(saved.webhook) : "",
  }
  const credentials: GoogleCredential | undefined = saved.credential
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
export function locked<T>(scope: MedusaContainer, work: () => Promise<T>) {
  return scope
    .resolve<ILockingModule>(Modules.LOCKING)
    .execute("google-sheets-sync:configuration", work, {
      provider: moduleFor(scope).config.lockProvider,
      timeout: 10,
    })
}
async function worksheetColumns(state: Runtime) {
  if (!state.credentials || !state.config.spreadsheetId)
    throw new SettingsError("Connect a worksheet to choose its columns.", 422)
  const book = new Workbook(
    { ...state.config, headers: ["SKU", "Price", "Quantity"] },
    state.credentials
  )
  try {
    await book.checkActive()
    return await book.listColumns()
  } catch (error) {
    throw new SettingsError(
      error instanceof WorkbookUnavailable
        ? error.message
        : "Could not load worksheet headers. Check the connection and try again.",
      422
    )
  }
}
export async function listWorksheetColumns(scope: MedusaContainer) {
  const state = await runtime(scope)
  return { revision: state.revision, ...(await worksheetColumns(state)) }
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
    serialColumn: config.serialColumn,
    statusColumn: config.statusColumn,
    columns: config.columns,
    spreadsheetId: config.spreadsheetId,
    sheetId: config.sheetId,
    locationId: config.locationId,
    currencyCode: config.currencyCode,
    removeBlankRows: config.removeBlankRows,
    colorSyncStatus: config.colorSyncStatus,
    sortBySku: config.sortBySku,
    twoWay: config.twoWay,
    automatic: config.automatic,
    serviceAccountEmail:
      credentials && "client_email" in credentials
        ? credentials.client_email
        : null,
    googleAccountConnected: !!credentials && "refreshToken" in credentials,
    oauthEnabled: oauthEnabled(),
    webhookConfigured: !!config.webhookSecret,
    verifiedAt: saved.verifiedAt || null,
    tabName: saved.tabName || null,
    locations: locations.map(({ id, name }) => ({ id, name })),
    headers:
      config.columnHeaders ??
      (enrollment?.data as unknown as SyncState | undefined)?.headers ??
      null,
  }
}
function stringField(data: Record<string, unknown>, key: string) {
  if (typeof data[key] !== "string")
    throw new SettingsError("Invalid " + key + ".")
  return (data[key] as string).trim()
}
function connectionTarget(input: Record<string, unknown>) {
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
  let webhook: string | undefined
  if (input.webhookSecret !== undefined && input.webhookSecret !== "") {
    webhook = stringField(input, "webhookSecret")
    if (webhook.length < 32 || webhook.length > 1024)
      throw new SettingsError(
        "Use a webhook secret between 32 and 1024 characters."
      )
  }
  return {
    spreadsheetId,
    sheetId,
    ...(webhook ? { webhook: seal(webhook) } : {}),
  }
}
type Target = ReturnType<typeof connectionTarget>
async function connectionInput(
  state: Runtime,
  target: Target,
  replacement?: GoogleCredential
) {
  const { spreadsheetId, sheetId } = target
  const credentials = replacement || state.credentials
  if (!credentials)
    throw new SettingsError(
      "Upload a Google service-account JSON key or sign in with Google in Connection."
    )
  const book = new Workbook(
    { spreadsheetId, sheetId, headers: ["SKU", "Price", "Qty"] },
    credentials
  )
  let tabName: string
  try {
    tabName = await book.verifyAccess()
  } catch (error) {
    if (error instanceof WorkbookUnavailable)
      throw new SettingsError(error.message, 422)
    throw new SettingsError(
      "Google could not verify this tab. Check its ID, enable the Sheets API and grant the connected Google account Editor access.",
      422
    )
  }
  return {
    spreadsheetId,
    sheetId,
    tabName,
    verifiedAt: new Date().toISOString(),
    ...(replacement ? { credential: seal(JSON.stringify(replacement)) } : {}),
    ...(target.webhook ? { webhook: target.webhook } : {}),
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
    (input.removeBlankRows !== undefined &&
      typeof input.removeBlankRows !== "boolean") ||
    (input.colorSyncStatus !== undefined &&
      typeof input.colorSyncStatus !== "boolean") ||
    (input.sortBySku !== undefined && typeof input.sortBySku !== "boolean") ||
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
  let columns: SheetColumns | undefined
  if (input.columns !== undefined) {
    try {
      columns = parseColumns(input.columns)
    } catch (error) {
      throw new SettingsError((error as Error).message)
    }
  }
  return {
    ...(columns ? { columns } : {}),
    locationId,
    currencyCode,
    ...(typeof input.removeBlankRows === "boolean"
      ? { removeBlankRows: input.removeBlankRows }
      : {}),
    ...(typeof input.colorSyncStatus === "boolean"
      ? { colorSyncStatus: input.colorSyncStatus }
      : {}),
    ...(typeof input.sortBySku === "boolean"
      ? { sortBySku: input.sortBySku }
      : {}),
    twoWay: input.twoWay,
    automatic: input.automatic,
  }
}
interface PendingConsent {
  actor: string
  state: string
  verifier: string
  expires: number
  target: Target
}
async function startConsent(
  state: Runtime,
  actor: string,
  input: Record<string, unknown>
) {
  if (!oauthEnabled())
    throw new SettingsError(
      "Configure the Google OAuth web client on the server to enable sign-in.",
      503
    )
  const target = connectionTarget(input)
  const { url, state: nonce, codeVerifier } = await consent()
  const pendingConsent = {
    actor,
    state: nonce,
    verifier: codeVerifier,
    expires: Date.now() + 600000,
    target,
  }
  const record = {
    id: "default",
    revision: state.revision + 1,
    data: {
      ...state.saved,
      pendingConsent: seal(JSON.stringify(pendingConsent)),
    },
  }
  if (state.revision) await state.service.updateSheetSyncConfigurations(record)
  else await state.service.createSheetSyncConfigurations(record)
  return { url }
}
async function finishConsent(
  state: Runtime,
  actor: string,
  input: Record<string, unknown>
) {
  const pending: PendingConsent | undefined = state.saved.pendingConsent
    ? JSON.parse(open(state.saved.pendingConsent))
    : undefined
  if (
    !pending ||
    typeof input.state !== "string" ||
    pending.state !== input.state ||
    pending.expires < Date.now() ||
    pending.actor !== actor ||
    typeof input.code !== "string" ||
    !input.code ||
    input.code.length > 4096
  )
    throw new SettingsError(
      "This Google sign-in expired or settings changed. Start sign-in again.",
      409
    )
  let refreshToken
  try {
    const { tokens } = await oauthClient().getToken({
      code: input.code,
      codeVerifier: pending.verifier,
    })
    refreshToken = tokens.refresh_token
  } catch {
    throw new SettingsError(
      "Google could not complete authorization. Start sign-in again.",
      422
    )
  }
  if (!refreshToken)
    throw new SettingsError(
      "Google did not grant offline access. Sign in again and approve access.",
      422
    )
  return connectionInput(state, pending.target, { refreshToken })
}
export async function changeSettings(
  scope: MedusaContainer,
  body: unknown,
  verifyOnly = false,
  actor?: string
) {
  if (!body || typeof body !== "object" || Array.isArray(body))
    throw new SettingsError("Invalid settings.")
  const input = body as Record<string, unknown>
  return locked(scope, async () => {
    const state = await runtime(scope)
    const oauthFinish =
      !verifyOnly && !!actor && input.section === "oauth-finish"
    if (!oauthFinish && input.revision !== state.revision)
      throw new SettingsError(
        "Settings changed since you opened this form. Reload the settings and try again.",
        409
      )
    if (!verifyOnly && actor && input.section === "oauth-start")
      return startConsent(state, actor, input)
    const disconnect = !verifyOnly && input.section === "disconnect"
    if (
      input.section !== "connection" &&
      !oauthFinish &&
      !disconnect &&
      (verifyOnly || input.section !== "sync")
    )
      throw new SettingsError("Unknown settings section.")
    const edits: Partial<Stored> = oauthFinish
      ? await finishConsent(state, actor!, input)
      : disconnect
        ? {}
        : input.section === "connection"
          ? await connectionInput(
              state,
              connectionTarget(input),
              input.serviceAccountJson === undefined ||
                input.serviceAccountJson === ""
                ? undefined
                : parseAccount(input.serviceAccountJson)
            )
          : await syncInput(scope, input)
    if (verifyOnly)
      return {
        verified: true,
        tabName: "tabName" in edits ? edits.tabName : null,
        verifiedAt: "verifiedAt" in edits ? edits.verifiedAt : null,
      }
    const saved: Stored = { ...state.saved, ...edits }
    saved.pendingConsent = null
    if (disconnect) {
      saved.credential = null
      saved.verifiedAt = null
    }
    const destinationChanged =
      bindingId({ ...state.config, ...edits }) !== bindingId(state.config)
    const statusEdited =
      input.section === "sync" && input.statusColumn !== undefined
    const serialEdited =
      input.section === "sync" && input.serialColumn !== undefined
    const mappingChanged = !!edits.columns || statusEdited || serialEdited
    if (
      saved.spreadsheetId !== state.config.spreadsheetId ||
      saved.sheetId !== state.saved.sheetId
    ) {
      saved.statusColumn = null
      saved.serialColumn = null
    }
    if (destinationChanged) saved.columnHeaders = null
    if (destinationChanged || mappingChanged) {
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
      const options = mappingChanged ? await worksheetColumns(state) : undefined
      if (statusEdited && options) {
        const selection = input.statusColumn
        if (selection === null) saved.statusColumn = null
        else {
          const found = options.statusColumns.find(
            (c) => c.letter === selection
          )
          if (!found || found.header !== input.selectedStatusHeader)
            throw new SettingsError(
              "The Sync status header changed. Refresh the columns and select it again.",
              409
            )
          saved.statusColumn = found
        }
      }
      if (
        mappingChanged &&
        saved.statusColumn &&
        (edits.columns ?? state.config.columns ?? defaultColumns).includes(
          saved.statusColumn.letter
        )
      )
        throw new SettingsError(
          "Choose a different column for Sync status.",
          422
        )
      if (serialEdited && options) {
        if (input.serialColumn === null) saved.serialColumn = null
        else {
          const found = options.columns.find(
            (c) => c.letter === input.serialColumn
          )
          if (
            !found?.header.trim() ||
            found.header !== input.selectedSerialHeader
          )
            throw new SettingsError(
              "The serial number header changed. Refresh the columns and select it again.",
              409
            )
          saved.serialColumn = found
        }
      }
      if (
        mappingChanged &&
        saved.serialColumn &&
        (saved.serialColumn.letter === saved.statusColumn?.letter ||
          (edits.columns ?? state.config.columns ?? defaultColumns).includes(
            saved.serialColumn.letter
          ))
      )
        throw new SettingsError(
          "Choose a different column for serial numbers.",
          422
        )
      if (edits.columns && options) {
        const available = options.columns
        const selected = edits.columns.map((letter) =>
          available.find((column) => column.letter === letter)
        )
        if (selected.some((column) => !column))
          throw new SettingsError(
            "A selected column is missing. Refresh the worksheet columns.",
            422
          )
        const headers = selected.map((column) => column!.header)
        if (
          !Array.isArray(input.selectedHeaders) ||
          JSON.stringify(headers) !== JSON.stringify(input.selectedHeaders)
        )
          throw new SettingsError(
            "The worksheet headers changed. Refresh the columns and review your selections.",
            409
          )
        if (headers.every((header) => header === "")) {
          if (!destinationChanged && previous?.baseline)
            throw new SettingsError(
              "Restore the headers in row 1 before remapping an enrolled worksheet.",
              422
            )
          saved.columnHeaders = null
        } else saved.columnHeaders = [headers[0], headers[1], headers[2]]
      }
      if (destinationChanged) saved.generation = randomUUID()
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
