import { defineRouteConfig } from "@medusajs/admin-sdk"
import {
  Button,
  Container,
  Heading,
  Text,
  Table,
  Tabs,
  usePrompt,
} from "@medusajs/ui"
import { useCallback, useEffect, useState } from "react"
import { sdk } from "../../../lib/client"

import {
  SettingsPanel,
  settingsEndpoint,
  type Settings,
} from "../../../components/sync-settings"

interface Status {
  configured: boolean
  automatic: boolean
  canPull: boolean
  twoWay: boolean
  canPush: boolean
  initialized: boolean
  rows: number
  lastPush: string | null
  lastRead: string | null
  lastError: string | null
  pendingExport: string | null
  backup: string | null
  issues: { sku: string; field?: string; message: string }[]
}
const endpoint = "/admin/google-sheets-sync"
const date = (value: string | null) =>
  value ? new Date(value).toLocaleString() : "Never"
export default function GoogleSheetsSettings() {
  const [state, setState] = useState<Status | null>(null)
  const prompt = usePrompt()
  const [tab, setTab] = useState("connection")
  const [settings, setSettings] = useState<Settings | null>(null)
  const [settingsError, setSettingsError] = useState("")
  const loadSettings = useCallback(async () => {
    try {
      setSettings(await sdk.client.fetch<Settings>(settingsEndpoint))
      setSettingsError("")
    } catch (e) {
      setSettingsError(
        e instanceof Error ? e.message : "Settings could not be loaded."
      )
    }
  }, [])
  useEffect(() => {
    void loadSettings()
  }, [loadSettings])
  const [error, setError] = useState("")
  const [busy, setBusy] = useState<"push" | "pull" | null>(null)
  const load = useCallback(async () => {
    try {
      const result = await sdk.client.fetch<Status>(endpoint)
      setState(result)
      setError("")
    } catch (e) {
      setError(e instanceof Error ? e.message : "Could not load sync status.")
    }
  }, [])
  useEffect(() => {
    void load()
  }, [load])
  const [authorizationMessage, setAuthorizationMessage] = useState("")
  useEffect(() => {
    const url = new URL(window.location.href)
    const state = url.searchParams.get("state")
    if (!state?.startsWith("sheets.")) return
    const code = url.searchParams.get("code")
    const denied = url.searchParams.has("error")
    for (const key of [
      "state",
      "code",
      "scope",
      "error",
      "authuser",
      "prompt",
      "hd",
    ])
      url.searchParams.delete(key)
    window.history.replaceState(window.history.state, "", url)
    if (!code || denied) {
      setAuthorizationMessage(
        "Google sign-in was cancelled. Your saved connection was kept."
      )
      return
    }
    sdk.client
      .fetch<Settings>(settingsEndpoint, {
        method: "POST",
        body: { section: "oauth-finish", state, code },
      })
      .then(async () => {
        await loadSettings()
        await load()
        setAuthorizationMessage(
          "Google account connected and worksheet verified."
        )
      })
      .catch((e) =>
        setAuthorizationMessage(
          e instanceof Error ? e.message : "Google sign-in failed. Try again."
        )
      )
  }, [load, loadSettings])
  async function sync(direction: "push" | "pull", cancelExport?: string) {
    setBusy(direction)
    setError("")
    try {
      setState(
        await sdk.client.fetch<Status>(endpoint + "/" + direction, {
          method: "POST",
          body: cancelExport ? { cancelExport } : undefined,
        })
      )
    } catch (e) {
      await load()
      setError(e instanceof Error ? e.message : "Sync could not complete.")
    } finally {
      setBusy(null)
    }
  }
  return (
    <div className="flex flex-col gap-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <Heading level="h1">Google Sheets Sync</Heading>
        <div className="flex flex-wrap gap-2">
          <Button
            variant="secondary"
            disabled={!state?.canPull || !state.initialized || !!busy}
            isLoading={busy === "pull"}
            onClick={() => sync("pull")}
          >
            Sheet to Store
          </Button>
          <Button
            disabled={!state?.canPush || !state.configured || !!busy}
            isLoading={busy === "push"}
            onClick={() => sync("push")}
          >
            Store to Sheet
          </Button>
        </div>
      </div>
      {authorizationMessage && (
        <Text role="status">{authorizationMessage}</Text>
      )}
      {error && (
        <Text role="alert" className="text-ui-fg-error">
          {error}
        </Text>
      )}
      <Tabs value={tab} onValueChange={setTab}>
        <Tabs.List>
          <Tabs.Trigger value="connection">Connection</Tabs.Trigger>
          <Tabs.Trigger value="sync">Sync settings</Tabs.Trigger>
          <Tabs.Trigger value="activity">Activity</Tabs.Trigger>
        </Tabs.List>
        {(["connection", "sync"] as const).map((section) => (
          <Tabs.Content value={section} key={section} className="mt-3">
            {settingsError ? (
              <Container>
                <Text role="alert">{settingsError}</Text>
                <Button variant="secondary" onClick={loadSettings}>
                  Retry
                </Button>
              </Container>
            ) : settings ? (
              <SettingsPanel
                section={section}
                settings={settings}
                onSave={(v) => {
                  setSettings(v)
                  void load()
                }}
              />
            ) : (
              <Container role="status">Loading settings…</Container>
            )}
          </Tabs.Content>
        ))}
        <Tabs.Content value="activity" className="mt-3">
          <Container className="flex flex-col gap-y-4">
            <Heading level="h2">Sync activity</Heading>
            {state && (
              <Text>
                {!state.automatic
                  ? "Automatic sync is paused. Manual sync is available."
                  : state.twoWay
                    ? "Prices and stock sync both ways. Newly published SKUs are added automatically."
                    : "Sheet edits sync to the store automatically. Use Store to Sheet to export store changes and new SKUs."}
              </Text>
            )}
            {state ? (
              <>
                <Text>
                  {state.rows} {state.rows === 1 ? "SKU" : "SKUs"} · Last push{" "}
                  {date(state.lastPush)} · Last sheet read{" "}
                  {date(state.lastRead)}
                </Text>
                {state.lastError && <Text role="alert">{state.lastError}</Text>}
                {state.pendingExport && state.canPush && (
                  <Button
                    variant="secondary"
                    disabled={!!busy}
                    onClick={async () => {
                      const pending = state.pendingExport
                      if (
                        pending &&
                        (await prompt({
                          title: "Abandon pending export?",
                          description:
                            "Keep the current sheet edits and discard the pending export. If Google already applied it, sync will finish recording it.",
                          confirmText: "Abandon export",
                          cancelText: "Keep export",
                        }))
                      )
                        await sync("push", pending)
                    }}
                  >
                    Abandon pending export
                  </Button>
                )}
                {state.backup && (
                  <Text>
                    Review values preserved in the tab “{state.backup}
                    ”.
                  </Text>
                )}
                {state.issues.length > 0 && (
                  <div className="overflow-x-auto">
                    <Table>
                      <Table.Header>
                        <Table.Row>
                          <Table.HeaderCell>SKU</Table.HeaderCell>
                          <Table.HeaderCell>Field</Table.HeaderCell>
                          <Table.HeaderCell>Issue</Table.HeaderCell>
                        </Table.Row>
                      </Table.Header>
                      <Table.Body>
                        {state.issues.map((issue, i) => (
                          <Table.Row key={i}>
                            <Table.Cell>
                              {issue.sku || "Missing SKU"}
                            </Table.Cell>
                            <Table.Cell>{issue.field || "Row"}</Table.Cell>
                            <Table.Cell>{issue.message}</Table.Cell>
                          </Table.Row>
                        ))}
                      </Table.Body>
                    </Table>
                  </div>
                )}
              </>
            ) : (
              !error && <Text>Loading sync status…</Text>
            )}
            <div>
              <Button variant="secondary" disabled={!!busy} onClick={load}>
                Refresh status
              </Button>
            </div>
          </Container>
        </Tabs.Content>
      </Tabs>
    </div>
  )
}
export const config = defineRouteConfig({ label: "Google Sheets Sync" })
