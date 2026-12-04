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
import { useRef, useState, type ReactNode } from "react"
import { sdk } from "../lib/client"

export interface Settings {
  revision: number
  spreadsheetId: string
  sheetId: number
  tabName: string | null
  serviceAccountEmail: string | null
  webhookConfigured: boolean
  verifiedAt: string | null
  locationId: string
  currencyCode: string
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
    spreadsheetId: settings.spreadsheetId,
    sheetId: String(settings.sheetId),
    webhookSecret: "",
    serviceAccountJson: "",
    locationId: settings.locationId,
    currencyCode: settings.currencyCode.toUpperCase(),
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
  const [busy, setBusy] = useState<"verify" | "save" | null>(null)
  const [message, setMessage] = useState("")
  const [error, setError] = useState("")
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
  async function submit(action: "save" | "verify") {
    if (!draft || busy || !form.current?.reportValidity()) return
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
          currencyCode: draft.currencyCode,
          automatic: draft.automatic,
          twoWay: draft.twoWay,
        }
    try {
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
            <Row label="Service account">
              {settings.serviceAccountEmail || "No service account connected"}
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
              ).join(" · ")}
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
