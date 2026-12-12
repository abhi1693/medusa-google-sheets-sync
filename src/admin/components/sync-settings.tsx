import {
  defaultColumns,
  type SheetColumns,
  type WorksheetColumn,
} from "../../sync/columns"
import {
  Alert,
  Button,
  Container,
  Drawer,
  Heading,
  Input,
  Label,
  Select,
  Switch,
  Text,
  usePrompt,
} from "@medusajs/ui"
import { useEffect, useRef, useState, type ReactNode } from "react"
import { sdk } from "../lib/client"

export interface Settings {
  serialColumn?: WorksheetColumn | null
  statusColumn?: WorksheetColumn | null
  columns: SheetColumns
  revision: number
  spreadsheetId: string
  sheetId: number
  tabName: string | null
  oauthEnabled: boolean
  googleAccountConnected: boolean
  serviceAccountEmail: string | null
  webhookConfigured: boolean
  verifiedAt: string | null
  locationId: string
  currencyCode: string
  removeBlankRows: boolean
  colorSyncStatus: boolean
  sortBySku: boolean
  twoWay: boolean
  automatic: boolean
  locations: { id: string; name: string }[]
  headers: string[] | null
  canManage: boolean
}
export const settingsEndpoint = "/admin/google-sheets-sync/settings"
type Section = "connection" | "sync"
function Row({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="grid gap-1 border-t border-ui-border-base px-6 py-3 sm:grid-cols-[minmax(9rem,1fr)_2fr]">
      <dt className="text-ui-fg-subtle txt-small">{label}</dt>
      <dd className="min-w-0 break-words txt-small">{children}</dd>
    </div>
  )
}
const errorText = (e: unknown) =>
  e instanceof Error ? e.message : "The request could not be completed."
function draftOf(settings: Settings) {
  return {
    revision: settings.revision,
    mappingEdited: false,
    serialEdited: false,
    serialColumn: settings.serialColumn ?? null,
    statusEdited: false,
    statusColumn: settings.statusColumn ?? null,
    selectedHeaders: settings.headers ?? ["", "", ""],
    columns: settings.columns ?? defaultColumns,
    spreadsheetId: settings.spreadsheetId,
    sheetId: String(settings.sheetId),
    webhookSecret: "",
    serviceAccountJson: "",
    locationId: settings.locationId,
    currencyCode: settings.currencyCode.toUpperCase(),
    removeBlankRows: settings.removeBlankRows,
    colorSyncStatus: settings.colorSyncStatus,
    sortBySku: settings.sortBySku,
    twoWay: settings.twoWay,
    automatic: settings.automatic,
  }
}
export function SettingsPanel({
  section,
  settings,
  onSave,
}: {
  section: Section
  settings: Settings
  onSave: (s: Settings) => void
}) {
  const connection = section === "connection"
  const [draft, setDraft] = useState<ReturnType<typeof draftOf> | null>(null)
  const [initial, setInitial] = useState<ReturnType<typeof draftOf> | null>(
    null
  )
  const [busy, setBusy] = useState<
    "verify" | "save" | "oauth" | "disconnect" | null
  >(null)
  const [message, setMessage] = useState("")
  const [error, setError] = useState("")
  const [available, setAvailable] = useState<WorksheetColumn[] | null>(null)
  const [statusColumns, setStatusColumns] = useState<WorksheetColumn[]>([])
  const [columnError, setColumnError] = useState("")
  const [reload, setReload] = useState(0)
  const openRevision = connection ? undefined : draft?.revision
  useEffect(() => {
    if (openRevision === undefined || !settings.spreadsheetId) return
    let active = true
    setAvailable(null)
    setColumnError("")
    sdk.client
      .fetch<{
        revision: number
        columns: WorksheetColumn[]
        statusColumns: WorksheetColumn[]
      }>(settingsEndpoint + "?view=columns")
      .then((result) => {
        if (!active) return
        if (result.revision !== openRevision)
          throw new Error(
            "Settings changed. Close this form and reload the page."
          )
        setAvailable(result.columns)
        setStatusColumns(result.statusColumns)
      })
      .catch((error) => {
        if (active) setColumnError(errorText(error))
      })
    return () => {
      active = false
    }
  }, [openRevision, settings.spreadsheetId, reload])
  const form = useRef<HTMLFormElement>(null)
  const trigger = useRef<HTMLButtonElement>(null)
  const prompt = usePrompt()
  const location =
    settings.locations.find((l) => l.id === settings.locationId)?.name ||
    settings.locationId ||
    "Choose a stock location"
  const url = settings.spreadsheetId
    ? "https://docs.google.com/spreadsheets/d/" +
      encodeURIComponent(settings.spreadsheetId) +
      "/edit#gid=" +
      settings.sheetId
    : null
  function begin() {
    const next = draftOf(settings)
    setInitial(next)
    setDraft(next)
    setMessage("")
    setError("")
  }
  async function close() {
    if (busy) return
    if (
      JSON.stringify(draft) !== JSON.stringify(initial) &&
      !(await prompt({
        title: "Discard changes?",
        description: "Your settings have unsaved changes.",
        confirmText: "Discard",
        cancelText: "Keep editing",
      }))
    )
      return
    setDraft(null)
    setError("")
    setMessage("")
  }
  function update(fields: Partial<ReturnType<typeof draftOf>>) {
    setDraft((previous) => previous && { ...previous, ...fields })
    setMessage("")
    setError("")
  }
  function updateWorkbook(value: string) {
    try {
      const url = new URL(value)
      const id =
        url.hostname === "docs.google.com" &&
        url.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/)?.[1]
      if (id) {
        const gid =
          new URLSearchParams(url.hash.slice(1)).get("gid") ??
          url.searchParams.get("gid")
        update({ spreadsheetId: id, ...(gid !== null ? { sheetId: gid } : {}) })
        return
      }
    } catch {
      /* Plain spreadsheet IDs are valid inputs. */
    }
    update({ spreadsheetId: value })
  }
  function selectedColumn(index: number) {
    return available?.find(
      (option) =>
        option.letter === draft?.columns[index] &&
        option.header === draft.selectedHeaders[index]
    )
  }
  async function submit(action: "save" | "verify" | "oauth") {
    if (!draft || busy || !form.current?.reportValidity()) return
    if (
      !connection &&
      draft.mappingEdited &&
      (new Set(draft.columns).size !== 3 ||
        !draft.columns.every((_, index) => selectedColumn(index)))
    ) {
      setError("Choose three different worksheet columns.")
      return
    }
    if (
      !connection &&
      (draft.statusEdited || draft.mappingEdited) &&
      draft.statusColumn &&
      draft.columns.includes(draft.statusColumn.letter)
    ) {
      setError("Choose a different column for Sync status.")
      return
    }
    setBusy(action)
    setError("")
    setMessage("")
    const body = connection
      ? {
          section,
          revision: draft.revision,
          spreadsheetId: draft.spreadsheetId.trim(),
          sheetId: Number(draft.sheetId),
          serviceAccountJson: draft.serviceAccountJson,
          webhookSecret: draft.webhookSecret,
        }
      : {
          section,
          revision: draft.revision,
          locationId: draft.locationId,
          ...(draft.mappingEdited
            ? {
                columns: draft.columns,
                selectedHeaders: draft.selectedHeaders,
              }
            : {}),
          ...(draft.serialEdited
            ? {
                serialColumn: draft.serialColumn?.letter ?? null,
                selectedSerialHeader: draft.serialColumn?.header,
              }
            : {}),
          ...(draft.statusEdited
            ? {
                statusColumn: draft.statusColumn?.letter ?? null,
                selectedStatusHeader: draft.statusColumn?.header,
              }
            : {}),
          currencyCode: draft.currencyCode,
          automatic: draft.automatic,
          removeBlankRows: draft.removeBlankRows,
          colorSyncStatus: draft.colorSyncStatus,
          sortBySku: draft.sortBySku,
          twoWay: draft.twoWay,
        }
    try {
      if (action === "oauth") {
        const { url } = await sdk.client.fetch<{ url: string }>(
          settingsEndpoint,
          {
            method: "POST",
            body: {
              ...body,
              section: "oauth-start",
              serviceAccountJson: undefined,
            },
          }
        )
        window.location.assign(url)
        return
      }
      if (action === "verify") {
        const result = await sdk.client.fetch<{
          tabName: string
          verifiedAt: string
        }>(settingsEndpoint + "/verify", { method: "POST", body })
        setMessage(
          "Verified editor access to " +
            result.tabName +
            " at " +
            new Date(result.verifiedAt).toLocaleString() +
            "."
        )
      } else {
        const saved = await sdk.client.fetch<Settings>(settingsEndpoint, {
          method: "POST",
          body,
        })
        onSave(saved)
        setDraft(null)
        setMessage("Settings saved.")
      }
    } catch (e) {
      setError(errorText(e))
    } finally {
      setBusy(null)
    }
  }
  async function disconnect() {
    if (
      !draft ||
      busy ||
      !(await prompt({
        title: "Remove saved Google credential?",
        description:
          "Sync will pause until you connect a Google account. The worksheet and enrollment are kept.",
        confirmText: "Remove",
        cancelText: "Cancel",
      }))
    )
      return
    setBusy("disconnect")
    try {
      const saved = await sdk.client.fetch<Settings>(settingsEndpoint, {
        method: "POST",
        body: { section: "disconnect", revision: draft.revision },
      })
      onSave(saved)
      setDraft(null)
      setMessage("Google credential removed.")
    } catch (e) {
      setError(errorText(e))
    } finally {
      setBusy(null)
    }
  }
  return (
    <Container className="divide-y p-0">
      <div className="flex items-center justify-between gap-3 px-6 py-4">
        <Heading level="h2">
          {connection ? "Google Sheets connection" : "Synchronization"}
        </Heading>
        {settings.canManage && (
          <Button
            ref={trigger}
            variant="secondary"
            size="small"
            onClick={begin}
          >
            {connection ? "Edit connection" : "Edit sync settings"}
          </Button>
        )}
      </div>
      <dl>
        {connection ? (
          <>
            <Row label="Workbook">
              {url ? (
                <a
                  className="text-ui-fg-interactive underline"
                  href={url}
                  target="_blank"
                  rel="noreferrer"
                >
                  {settings.spreadsheetId}
                </a>
              ) : (
                "Not configured"
              )}
            </Row>
            <Row label="Worksheet">
              {settings.tabName ? settings.tabName + " · " : ""}Tab ID{" "}
              {settings.sheetId}
            </Row>
            <Row label="Google authorization">
              {settings.googleAccountConnected
                ? "Connected with Google sign-in"
                : settings.serviceAccountEmail || "No Google account connected"}
            </Row>
            <Row label="Edit notification endpoint">
              <code>/hooks/google-sheets-sync</code>
            </Row>
            <Row label="Webhook secret">
              {settings.webhookConfigured ? "Configured" : "Not configured"}
            </Row>
            <Row label="Last verified on save">
              {settings.verifiedAt
                ? new Date(settings.verifiedAt).toLocaleString()
                : "No saved verification yet"}
            </Row>
          </>
        ) : (
          <>
            <Row label="Automatic sync">
              {settings.automatic ? "Enabled" : "Paused"}
            </Row>
            <Row label="Row order">
              {settings.sortBySku ? "SKU (A–Z)" : "Keep sheet order"}
            </Row>
            <Row label="Blank rows">
              {settings.removeBlankRows ? "Remove" : "Keep"}
            </Row>
            <Row label="Sync colors">
              {settings.colorSyncStatus ? "Enabled" : "Off"}
            </Row>
            <Row label="Direction">
              {settings.twoWay ? "Two-way" : "Sheet to Store"}
            </Row>
            <Row label="Stock location">{location}</Row>
            <Row label="Price currency">
              {settings.currencyCode.toUpperCase()}
            </Row>
            <Row label="Sheet columns">
              {(
                settings.headers || [
                  "SKU",
                  "Price (" + settings.currencyCode.toUpperCase() + ")",
                  settings.locationId ? location + " (Qty)" : "Location (Qty)",
                ]
              )
                .map(
                  (header, i) =>
                    (settings.columns ?? defaultColumns)[i] + " · " + header
                )
                .join(" / ")}
            </Row>
            <Row label="Serial number column">
              {settings.serialColumn
                ? settings.serialColumn.letter +
                  " · " +
                  settings.serialColumn.header
                : "Not mapped"}
            </Row>
            <Row label="Sync status column">
              {settings.statusColumn
                ? settings.statusColumn.letter +
                  " · " +
                  (settings.statusColumn.header || "Sync status")
                : "Automatic"}
            </Row>
            <Row label="Scheduled check">Every minute</Row>
          </>
        )}
      </dl>
      {!draft && message && (
        <div role="status" className="px-6 py-3 txt-small text-ui-fg-subtle">
          {message}
        </div>
      )}
      <Drawer
        open={!!draft}
        onOpenChange={(v) => {
          if (!v) void close()
        }}
      >
        <Drawer.Content
          onEscapeKeyDown={(e) => {
            e.preventDefault()
            void close()
          }}
          onCloseAutoFocus={(e) => {
            e.preventDefault()
            trigger.current?.focus()
          }}
        >
          <Drawer.Header>
            <Drawer.Title>
              {connection ? "Edit connection" : "Edit sync settings"}
            </Drawer.Title>
            <Drawer.Description className="sr-only">
              {connection
                ? "Connect a Google spreadsheet and manage its credentials."
                : "Configure automatic updates, stock location and price currency."}
            </Drawer.Description>
          </Drawer.Header>
          {draft && (
            <form
              className="flex min-h-0 flex-1 flex-col"
              ref={form}
              onSubmit={(e) => {
                e.preventDefault()
                void submit("save")
              }}
            >
              <Drawer.Body className="overflow-y-auto">
                <fieldset disabled={!!busy} className="flex flex-col gap-5">
                  {connection ? (
                    <>
                      <div>
                        <Label htmlFor="sheets-book">
                          Spreadsheet ID or URL
                        </Label>
                        <Input
                          id="sheets-book"
                          required
                          value={draft.spreadsheetId}
                          onChange={(e) => updateWorkbook(e.target.value)}
                        />
                      </div>
                      <div>
                        <Label htmlFor="sheets-tab">Tab ID (gid)</Label>
                        <Input
                          id="sheets-tab"
                          required
                          type="number"
                          min="0"
                          max="2147483647"
                          step="1"
                          value={draft.sheetId}
                          onChange={(e) => update({ sheetId: e.target.value })}
                        />
                      </div>
                      <div className="flex flex-wrap gap-2">
                        <Button
                          type="button"
                          variant="secondary"
                          disabled={!settings.oauthEnabled || !!busy}
                          isLoading={busy === "oauth"}
                          onClick={() => submit("oauth")}
                        >
                          Sign in with Google
                        </Button>
                        {(settings.serviceAccountEmail ||
                          settings.googleAccountConnected) && (
                          <Button
                            type="button"
                            variant="secondary"
                            disabled={!!busy}
                            onClick={disconnect}
                          >
                            {settings.serviceAccountEmail
                              ? "Remove saved JSON"
                              : "Disconnect Google account"}
                          </Button>
                        )}
                      </div>
                      <Text size="small">
                        {settings.oauthEnabled
                          ? "Google sign-in verifies and saves this workbook. It replaces the current credential after verification."
                          : "Google sign-in requires a web OAuth client configured on the server."}
                      </Text>
                      <div>
                        <Label htmlFor="sheets-account">
                          {settings.serviceAccountEmail
                            ? "Replace service-account JSON"
                            : "Upload service-account JSON"}
                        </Label>
                        <Input
                          id="sheets-account"
                          type="file"
                          accept=".json,application/json"
                          onChange={async (e) => {
                            const file = e.currentTarget.files?.[0]
                            update({ serviceAccountJson: "" })
                            if (!file) return
                            if (file.size > 32768) {
                              e.currentTarget.value = ""
                              setError("Choose a key file under 32 KB.")
                              return
                            }
                            try {
                              update({ serviceAccountJson: await file.text() })
                            } catch {
                              setError("The key file could not be read.")
                            }
                          }}
                        />
                        <Text size="small" className="mt-1 text-ui-fg-subtle">
                          {settings.serviceAccountEmail
                            ? "Leave empty to keep the current credentials."
                            : "Choose the JSON key for the service account with editor access to this workbook."}
                        </Text>
                      </div>
                      <div>
                        <Label htmlFor="sheets-secret">
                          Replace webhook secret
                        </Label>
                        <Input
                          id="sheets-secret"
                          type="password"
                          minLength={32}
                          maxLength={1024}
                          autoComplete="new-password"
                          value={draft.webhookSecret}
                          onChange={(e) =>
                            update({ webhookSecret: e.target.value })
                          }
                        />
                        <Text size="small" className="mt-1 text-ui-fg-subtle">
                          Use the same secret in Apps Script. Leave empty to
                          keep the current secret.
                        </Text>
                      </div>
                    </>
                  ) : (
                    <>
                      <div className="flex justify-between gap-3">
                        <Label htmlFor="sheets-auto">Automatic sync</Label>
                        <Switch
                          id="sheets-auto"
                          checked={draft.automatic}
                          onCheckedChange={(automatic) => update({ automatic })}
                        />
                      </div>
                      <div>
                        <div className="flex justify-between gap-3">
                          <Label htmlFor="sheets-sort-sku">
                            Sort rows by SKU (A–Z)
                          </Label>
                          <Switch
                            id="sheets-sort-sku"
                            checked={draft.sortBySku}
                            onCheckedChange={(sortBySku) =>
                              update({ sortBySku })
                            }
                          />
                        </div>
                        <Text size="small" className="mt-1 text-ui-fg-subtle">
                          After each sync, sort complete rows by the mapped SKU
                          column. The header stays in place. Map a serial number
                          column below to renumber the sorted rows.
                        </Text>
                      </div>
                      <div>
                        <div className="flex justify-between gap-3">
                          <Label htmlFor="sheets-remove-blanks">
                            Remove blank rows
                          </Label>
                          <Switch
                            id="sheets-remove-blanks"
                            checked={draft.removeBlankRows}
                            onCheckedChange={(removeBlankRows) =>
                              update({ removeBlankRows })
                            }
                          />
                        </div>
                        <Text size="small" className="mt-1 text-ui-fg-subtle">
                          Delete empty rows in the data and rows containing only
                          a mapped serial number. Keep rows with notes or
                          formulas.
                        </Text>
                      </div>
                      <div>
                        <div className="flex justify-between gap-3">
                          <Label htmlFor="sheets-colors">
                            Color cells by sync status
                          </Label>
                          <Switch
                            id="sheets-colors"
                            checked={draft.colorSyncStatus}
                            onCheckedChange={(colorSyncStatus) =>
                              update({ colorSyncStatus })
                            }
                          />
                        </div>
                        <Text size="small" className="mt-1 text-ui-fg-subtle">
                          Color price, quantity and sync status separately.
                          Green means synced, red means failed, and amber means
                          pending, different or partially synced.
                        </Text>
                      </div>
                      <div>
                        <Label htmlFor="sheets-mode">Sync direction</Label>
                        <Select
                          value={draft.twoWay ? "two" : "one"}
                          onValueChange={(mode) =>
                            update({ twoWay: mode === "two" })
                          }
                        >
                          <Select.Trigger id="sheets-mode">
                            <Select.Value />
                          </Select.Trigger>
                          <Select.Content>
                            <Select.Item value="two">Two-way</Select.Item>
                            <Select.Item value="one">
                              Sheet to Store
                            </Select.Item>
                          </Select.Content>
                        </Select>
                      </div>
                      <div>
                        <Label htmlFor="sheets-location">Stock location</Label>
                        <Select
                          required
                          value={draft.locationId}
                          onValueChange={(locationId) => update({ locationId })}
                        >
                          <Select.Trigger id="sheets-location">
                            <Select.Value placeholder="Select location" />
                          </Select.Trigger>
                          <Select.Content>
                            {settings.locations.map((l) => (
                              <Select.Item key={l.id} value={l.id}>
                                {l.name}
                              </Select.Item>
                            ))}
                          </Select.Content>
                        </Select>
                      </div>
                      <div>
                        <Label htmlFor="sheets-currency">Price currency</Label>
                        <Input
                          id="sheets-currency"
                          required
                          minLength={3}
                          maxLength={3}
                          pattern="[A-Za-z]{3}"
                          value={draft.currencyCode}
                          onChange={(e) =>
                            update({
                              currencyCode: e.target.value.toUpperCase(),
                            })
                          }
                        />
                      </div>
                      <fieldset className="space-y-2">
                        <legend className="txt-compact-small-plus">
                          Sheet column mapping
                        </legend>
                        {!settings.spreadsheetId ? (
                          <Text size="small">
                            Connect a worksheet to choose its columns.
                          </Text>
                        ) : columnError ? (
                          <Alert variant="error" role="alert">
                            {columnError}
                          </Alert>
                        ) : available === null ? (
                          <Text size="small" role="status">
                            Loading worksheet columns…
                          </Text>
                        ) : !available.length ? (
                          <Text size="small">
                            Add text headers to row 1, then refresh the columns.
                          </Text>
                        ) : (
                          ["SKU", "Price", "Quantity"].map((label, index) => (
                            <div key={label}>
                              <Label htmlFor={"sheets-column-" + index}>
                                {label} column
                              </Label>
                              <Select
                                value={selectedColumn(index)?.letter ?? ""}
                                onValueChange={(letter) => {
                                  const columns: SheetColumns = [
                                    ...draft.columns,
                                  ]
                                  columns[index] = letter
                                  const selectedHeaders = [
                                    ...draft.selectedHeaders,
                                  ]
                                  selectedHeaders[index] = available.find(
                                    (option) => option.letter === letter
                                  )!.header
                                  update({
                                    columns,
                                    selectedHeaders,
                                    mappingEdited: true,
                                  })
                                }}
                              >
                                <Select.Trigger id={"sheets-column-" + index}>
                                  <Select.Value placeholder="Select a worksheet column" />
                                </Select.Trigger>
                                <Select.Content>
                                  {available.map(({ letter, header }) => (
                                    <Select.Item key={letter} value={letter}>
                                      {header
                                        ? letter + " · " + header
                                        : letter}
                                    </Select.Item>
                                  ))}
                                </Select.Content>
                              </Select>
                            </div>
                          ))
                        )}
                        {available && !columnError && (
                          <div>
                            <Label htmlFor="sheets-serial-column">
                              Serial number column (optional)
                            </Label>
                            <Select
                              value={draft.serialColumn?.letter ?? "none"}
                              onValueChange={(letter) =>
                                update({
                                  serialColumn:
                                    available.find(
                                      (c) => c.letter === letter
                                    ) ?? null,
                                  serialEdited: true,
                                })
                              }
                            >
                              <Select.Trigger id="sheets-serial-column">
                                <Select.Value placeholder="Select a worksheet column" />
                              </Select.Trigger>
                              <Select.Content>
                                <Select.Item value="none">
                                  Not mapped
                                </Select.Item>
                                {available
                                  .filter((c) => c.header.trim())
                                  .map(({ letter, header }) => (
                                    <Select.Item
                                      key={letter}
                                      value={letter}
                                      disabled={
                                        draft.columns.includes(letter) ||
                                        draft.statusColumn?.letter === letter
                                      }
                                    >
                                      {letter + " · " + header}
                                    </Select.Item>
                                  ))}
                              </Select.Content>
                            </Select>
                            <Text
                              size="small"
                              className="mt-1 text-ui-fg-subtle"
                            >
                              Sync replaces this column with numbers starting at
                              1 in sheet order. Rows without a SKU are cleared
                              in this column.
                            </Text>
                          </div>
                        )}
                        {available && !columnError && (
                          <div>
                            <Label htmlFor="sheets-status-column">
                              Sync status column
                            </Label>
                            <Select
                              value={draft.statusColumn?.letter ?? "auto"}
                              onValueChange={(letter) =>
                                update({
                                  statusColumn:
                                    statusColumns.find(
                                      (column) => column.letter === letter
                                    ) ?? null,
                                  statusEdited: true,
                                })
                              }
                            >
                              <Select.Trigger id="sheets-status-column">
                                <Select.Value placeholder="Select a worksheet column" />
                              </Select.Trigger>
                              <Select.Content>
                                <Select.Item value="auto">
                                  Automatic
                                </Select.Item>
                                {statusColumns.map(({ letter, header }) => (
                                  <Select.Item
                                    key={letter}
                                    value={letter}
                                    disabled={
                                      draft.columns.includes(letter) ||
                                      draft.serialColumn?.letter === letter
                                    }
                                  >
                                    {letter +
                                      " · " +
                                      (header || "Blank header")}
                                  </Select.Item>
                                ))}
                              </Select.Content>
                            </Select>
                          </div>
                        )}
                        {settings.spreadsheetId && (
                          <Button
                            type="button"
                            variant="secondary"
                            size="small"
                            disabled={available === null && !columnError}
                            onClick={() => setReload((value) => value + 1)}
                          >
                            Refresh columns
                          </Button>
                        )}
                      </fieldset>
                      {(draft.locationId !== settings.locationId ||
                        draft.currencyCode.toLowerCase() !==
                          settings.currencyCode) && (
                        <Text size="small">
                          A new location or currency starts a new binding. Use
                          an empty tab for its first Store to Sheet export.
                        </Text>
                      )}
                    </>
                  )}
                  {message && (
                    <Alert variant="success" role="status">
                      {message}
                    </Alert>
                  )}
                  {error && (
                    <Alert variant="error" role="alert">
                      {error}
                    </Alert>
                  )}
                </fieldset>
              </Drawer.Body>
              <Drawer.Footer className="flex-wrap">
                <Button
                  type="button"
                  variant="secondary"
                  onClick={close}
                  disabled={!!busy}
                >
                  Cancel
                </Button>
                {connection && (
                  <Button
                    type="button"
                    variant="secondary"
                    onClick={() => submit("verify")}
                    disabled={!!busy}
                    isLoading={busy === "verify"}
                  >
                    Test connection
                  </Button>
                )}
                <Button
                  type="submit"
                  disabled={!!busy}
                  isLoading={busy === "save"}
                >
                  Save
                </Button>
              </Drawer.Footer>
            </form>
          )}
        </Drawer.Content>
      </Drawer>
    </Container>
  )
}
