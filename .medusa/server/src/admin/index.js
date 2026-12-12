"use strict";
const jsxRuntime = require("react/jsx-runtime");
const adminSdk = require("@medusajs/admin-sdk");
const ui = require("@medusajs/ui");
const react = require("react");
const Medusa = require("@medusajs/js-sdk");
const _interopDefault = (e) => e && e.__esModule ? e : { default: e };
const Medusa__default = /* @__PURE__ */ _interopDefault(Medusa);
const sdk = new Medusa__default.default({
  baseUrl: typeof __BACKEND_URL__ === "string" ? __BACKEND_URL__ : "/",
  auth: {
    type: typeof __AUTH_TYPE__ === "string" ? __AUTH_TYPE__ : "session",
    jwtTokenStorageKey: typeof __JWT_TOKEN_STORAGE_KEY__ === "string" ? __JWT_TOKEN_STORAGE_KEY__ : void 0
  }
});
const defaultColumns = ["A", "B", "C"];
const settingsEndpoint = "/admin/google-sheets-sync/settings";
function Row({ label, children }) {
  return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "grid gap-1 border-t border-ui-border-base px-6 py-3 sm:grid-cols-[minmax(9rem,1fr)_2fr]", children: [
    /* @__PURE__ */ jsxRuntime.jsx("dt", { className: "text-ui-fg-subtle txt-small", children: label }),
    /* @__PURE__ */ jsxRuntime.jsx("dd", { className: "min-w-0 break-words txt-small", children })
  ] });
}
const errorText = (e) => e instanceof Error ? e.message : "The request could not be completed.";
function draftOf(settings) {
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
    automatic: settings.automatic
  };
}
function SettingsPanel({
  section,
  settings,
  onSave
}) {
  const connection = section === "connection";
  const [draft, setDraft] = react.useState(null);
  const [initial, setInitial] = react.useState(
    null
  );
  const [busy, setBusy] = react.useState(null);
  const [message, setMessage] = react.useState("");
  const [error, setError] = react.useState("");
  const [available, setAvailable] = react.useState(null);
  const [statusColumns, setStatusColumns] = react.useState([]);
  const [columnError, setColumnError] = react.useState("");
  const [reload, setReload] = react.useState(0);
  const openRevision = connection ? void 0 : draft?.revision;
  react.useEffect(() => {
    if (openRevision === void 0 || !settings.spreadsheetId) return;
    let active = true;
    setAvailable(null);
    setColumnError("");
    sdk.client.fetch(settingsEndpoint + "?view=columns").then((result) => {
      if (!active) return;
      if (result.revision !== openRevision)
        throw new Error(
          "Settings changed. Close this form and reload the page."
        );
      setAvailable(result.columns);
      setStatusColumns(result.statusColumns);
    }).catch((error2) => {
      if (active) setColumnError(errorText(error2));
    });
    return () => {
      active = false;
    };
  }, [openRevision, settings.spreadsheetId, reload]);
  const form = react.useRef(null);
  const trigger = react.useRef(null);
  const prompt = ui.usePrompt();
  const location = settings.locations.find((l) => l.id === settings.locationId)?.name || settings.locationId || "Choose a stock location";
  const url = settings.spreadsheetId ? "https://docs.google.com/spreadsheets/d/" + encodeURIComponent(settings.spreadsheetId) + "/edit#gid=" + settings.sheetId : null;
  function begin() {
    const next = draftOf(settings);
    setInitial(next);
    setDraft(next);
    setMessage("");
    setError("");
  }
  async function close() {
    if (busy) return;
    if (JSON.stringify(draft) !== JSON.stringify(initial) && !await prompt({
      title: "Discard changes?",
      description: "Your settings have unsaved changes.",
      confirmText: "Discard",
      cancelText: "Keep editing"
    }))
      return;
    setDraft(null);
    setError("");
    setMessage("");
  }
  function update(fields) {
    setDraft((previous) => previous && { ...previous, ...fields });
    setMessage("");
    setError("");
  }
  function updateWorkbook(value) {
    try {
      const url2 = new URL(value);
      const id = url2.hostname === "docs.google.com" && url2.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/)?.[1];
      if (id) {
        const gid = new URLSearchParams(url2.hash.slice(1)).get("gid") ?? url2.searchParams.get("gid");
        update({ spreadsheetId: id, ...gid !== null ? { sheetId: gid } : {} });
        return;
      }
    } catch {
    }
    update({ spreadsheetId: value });
  }
  function selectedColumn(index) {
    return available?.find(
      (option) => option.letter === draft?.columns[index] && option.header === draft.selectedHeaders[index]
    );
  }
  async function submit(action) {
    if (!draft || busy || !form.current?.reportValidity()) return;
    if (!connection && draft.mappingEdited && (new Set(draft.columns).size !== 3 || !draft.columns.every((_, index) => selectedColumn(index)))) {
      setError("Choose three different worksheet columns.");
      return;
    }
    if (!connection && (draft.statusEdited || draft.mappingEdited) && draft.statusColumn && draft.columns.includes(draft.statusColumn.letter)) {
      setError("Choose a different column for Sync status.");
      return;
    }
    setBusy(action);
    setError("");
    setMessage("");
    const body = connection ? {
      section,
      revision: draft.revision,
      spreadsheetId: draft.spreadsheetId.trim(),
      sheetId: Number(draft.sheetId),
      serviceAccountJson: draft.serviceAccountJson,
      webhookSecret: draft.webhookSecret
    } : {
      section,
      revision: draft.revision,
      locationId: draft.locationId,
      ...draft.mappingEdited ? {
        columns: draft.columns,
        selectedHeaders: draft.selectedHeaders
      } : {},
      ...draft.serialEdited ? {
        serialColumn: draft.serialColumn?.letter ?? null,
        selectedSerialHeader: draft.serialColumn?.header
      } : {},
      ...draft.statusEdited ? {
        statusColumn: draft.statusColumn?.letter ?? null,
        selectedStatusHeader: draft.statusColumn?.header
      } : {},
      currencyCode: draft.currencyCode,
      automatic: draft.automatic,
      removeBlankRows: draft.removeBlankRows,
      colorSyncStatus: draft.colorSyncStatus,
      sortBySku: draft.sortBySku,
      twoWay: draft.twoWay
    };
    try {
      if (action === "oauth") {
        const { url: url2 } = await sdk.client.fetch(
          settingsEndpoint,
          {
            method: "POST",
            body: {
              ...body,
              section: "oauth-start",
              serviceAccountJson: void 0
            }
          }
        );
        window.location.assign(url2);
        return;
      }
      if (action === "verify") {
        const result = await sdk.client.fetch(settingsEndpoint + "/verify", { method: "POST", body });
        setMessage(
          "Verified editor access to " + result.tabName + " at " + new Date(result.verifiedAt).toLocaleString() + "."
        );
      } else {
        const saved = await sdk.client.fetch(settingsEndpoint, {
          method: "POST",
          body
        });
        onSave(saved);
        setDraft(null);
        setMessage("Settings saved.");
      }
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(null);
    }
  }
  async function disconnect() {
    if (!draft || busy || !await prompt({
      title: "Remove saved Google credential?",
      description: "Sync will pause until you connect a Google account. The worksheet and enrollment are kept.",
      confirmText: "Remove",
      cancelText: "Cancel"
    }))
      return;
    setBusy("disconnect");
    try {
      const saved = await sdk.client.fetch(settingsEndpoint, {
        method: "POST",
        body: { section: "disconnect", revision: draft.revision }
      });
      onSave(saved);
      setDraft(null);
      setMessage("Google credential removed.");
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(null);
    }
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(ui.Container, { className: "divide-y p-0", children: [
    /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex items-center justify-between gap-3 px-6 py-4", children: [
      /* @__PURE__ */ jsxRuntime.jsx(ui.Heading, { level: "h2", children: connection ? "Google Sheets connection" : "Synchronization" }),
      settings.canManage && /* @__PURE__ */ jsxRuntime.jsx(
        ui.Button,
        {
          ref: trigger,
          variant: "secondary",
          size: "small",
          onClick: begin,
          children: connection ? "Edit connection" : "Edit sync settings"
        }
      )
    ] }),
    /* @__PURE__ */ jsxRuntime.jsx("dl", { children: connection ? /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Workbook", children: url ? /* @__PURE__ */ jsxRuntime.jsx(
        "a",
        {
          className: "text-ui-fg-interactive underline",
          href: url,
          target: "_blank",
          rel: "noreferrer",
          children: settings.spreadsheetId
        }
      ) : "Not configured" }),
      /* @__PURE__ */ jsxRuntime.jsxs(Row, { label: "Worksheet", children: [
        settings.tabName ? settings.tabName + " · " : "",
        "Tab ID",
        " ",
        settings.sheetId
      ] }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Google authorization", children: settings.googleAccountConnected ? "Connected with Google sign-in" : settings.serviceAccountEmail || "No Google account connected" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Edit notification endpoint", children: /* @__PURE__ */ jsxRuntime.jsx("code", { children: "/hooks/google-sheets-sync" }) }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Webhook secret", children: settings.webhookConfigured ? "Configured" : "Not configured" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Last verified on save", children: settings.verifiedAt ? new Date(settings.verifiedAt).toLocaleString() : "No saved verification yet" })
    ] }) : /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Automatic sync", children: settings.automatic ? "Enabled" : "Paused" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Row order", children: settings.sortBySku ? "SKU (A–Z)" : "Keep sheet order" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Blank rows", children: settings.removeBlankRows ? "Remove" : "Keep" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Sync colors", children: settings.colorSyncStatus ? "Enabled" : "Off" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Direction", children: settings.twoWay ? "Two-way" : "Sheet to Store" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Stock location", children: location }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Price currency", children: settings.currencyCode.toUpperCase() }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Sheet columns", children: (settings.headers || [
        "SKU",
        "Price (" + settings.currencyCode.toUpperCase() + ")",
        settings.locationId ? location + " (Qty)" : "Location (Qty)"
      ]).map(
        (header, i) => (settings.columns ?? defaultColumns)[i] + " · " + header
      ).join(" / ") }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Serial number column", children: settings.serialColumn ? settings.serialColumn.letter + " · " + settings.serialColumn.header : "Not mapped" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Sync status column", children: settings.statusColumn ? settings.statusColumn.letter + " · " + (settings.statusColumn.header || "Sync status") : "Automatic" }),
      /* @__PURE__ */ jsxRuntime.jsx(Row, { label: "Scheduled check", children: "Every minute" })
    ] }) }),
    !draft && message && /* @__PURE__ */ jsxRuntime.jsx("div", { role: "status", className: "px-6 py-3 txt-small text-ui-fg-subtle", children: message }),
    /* @__PURE__ */ jsxRuntime.jsx(
      ui.Drawer,
      {
        open: !!draft,
        onOpenChange: (v) => {
          if (!v) void close();
        },
        children: /* @__PURE__ */ jsxRuntime.jsxs(
          ui.Drawer.Content,
          {
            onEscapeKeyDown: (e) => {
              e.preventDefault();
              void close();
            },
            onCloseAutoFocus: (e) => {
              e.preventDefault();
              trigger.current?.focus();
            },
            children: [
              /* @__PURE__ */ jsxRuntime.jsxs(ui.Drawer.Header, { children: [
                /* @__PURE__ */ jsxRuntime.jsx(ui.Drawer.Title, { children: connection ? "Edit connection" : "Edit sync settings" }),
                /* @__PURE__ */ jsxRuntime.jsx(ui.Drawer.Description, { className: "sr-only", children: connection ? "Connect a Google spreadsheet and manage its credentials." : "Configure automatic updates, stock location and price currency." })
              ] }),
              draft && /* @__PURE__ */ jsxRuntime.jsxs(
                "form",
                {
                  className: "flex min-h-0 flex-1 flex-col",
                  ref: form,
                  onSubmit: (e) => {
                    e.preventDefault();
                    void submit("save");
                  },
                  children: [
                    /* @__PURE__ */ jsxRuntime.jsx(ui.Drawer.Body, { className: "overflow-y-auto", children: /* @__PURE__ */ jsxRuntime.jsxs("fieldset", { disabled: !!busy, className: "flex flex-col gap-5", children: [
                      connection ? /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-book", children: "Spreadsheet ID or URL" }),
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Input,
                            {
                              id: "sheets-book",
                              required: true,
                              value: draft.spreadsheetId,
                              onChange: (e) => updateWorkbook(e.target.value)
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-tab", children: "Tab ID (gid)" }),
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Input,
                            {
                              id: "sheets-tab",
                              required: true,
                              type: "number",
                              min: "0",
                              max: "2147483647",
                              step: "1",
                              value: draft.sheetId,
                              onChange: (e) => update({ sheetId: e.target.value })
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex flex-wrap gap-2", children: [
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Button,
                            {
                              type: "button",
                              variant: "secondary",
                              disabled: !settings.oauthEnabled || !!busy,
                              isLoading: busy === "oauth",
                              onClick: () => submit("oauth"),
                              children: "Sign in with Google"
                            }
                          ),
                          (settings.serviceAccountEmail || settings.googleAccountConnected) && /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Button,
                            {
                              type: "button",
                              variant: "secondary",
                              disabled: !!busy,
                              onClick: disconnect,
                              children: settings.serviceAccountEmail ? "Remove saved JSON" : "Disconnect Google account"
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", children: settings.oauthEnabled ? "Google sign-in verifies and saves this workbook. It replaces the current credential after verification." : "Google sign-in requires a web OAuth client configured on the server." }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-account", children: settings.serviceAccountEmail ? "Replace service-account JSON" : "Upload service-account JSON" }),
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Input,
                            {
                              id: "sheets-account",
                              type: "file",
                              accept: ".json,application/json",
                              onChange: async (e) => {
                                const file = e.currentTarget.files?.[0];
                                update({ serviceAccountJson: "" });
                                if (!file) return;
                                if (file.size > 32768) {
                                  e.currentTarget.value = "";
                                  setError("Choose a key file under 32 KB.");
                                  return;
                                }
                                try {
                                  update({ serviceAccountJson: await file.text() });
                                } catch {
                                  setError("The key file could not be read.");
                                }
                              }
                            }
                          ),
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", className: "mt-1 text-ui-fg-subtle", children: settings.serviceAccountEmail ? "Leave empty to keep the current credentials." : "Choose the JSON key for the service account with editor access to this workbook." })
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-secret", children: "Replace webhook secret" }),
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Input,
                            {
                              id: "sheets-secret",
                              type: "password",
                              minLength: 32,
                              maxLength: 1024,
                              autoComplete: "new-password",
                              value: draft.webhookSecret,
                              onChange: (e) => update({ webhookSecret: e.target.value })
                            }
                          ),
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", className: "mt-1 text-ui-fg-subtle", children: "Use the same secret in Apps Script. Leave empty to keep the current secret." })
                        ] })
                      ] }) : /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex justify-between gap-3", children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-auto", children: "Automatic sync" }),
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Switch,
                            {
                              id: "sheets-auto",
                              checked: draft.automatic,
                              onCheckedChange: (automatic) => update({ automatic })
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex justify-between gap-3", children: [
                            /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-sort-sku", children: "Sort rows by SKU (A–Z)" }),
                            /* @__PURE__ */ jsxRuntime.jsx(
                              ui.Switch,
                              {
                                id: "sheets-sort-sku",
                                checked: draft.sortBySku,
                                onCheckedChange: (sortBySku) => update({ sortBySku })
                              }
                            )
                          ] }),
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", className: "mt-1 text-ui-fg-subtle", children: "After each sync, sort complete rows by the mapped SKU column. The header stays in place. Map a serial number column below to renumber the sorted rows." })
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex justify-between gap-3", children: [
                            /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-remove-blanks", children: "Remove blank rows" }),
                            /* @__PURE__ */ jsxRuntime.jsx(
                              ui.Switch,
                              {
                                id: "sheets-remove-blanks",
                                checked: draft.removeBlankRows,
                                onCheckedChange: (removeBlankRows) => update({ removeBlankRows })
                              }
                            )
                          ] }),
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", className: "mt-1 text-ui-fg-subtle", children: "Delete empty rows in the data and rows containing only a mapped serial number. Keep rows with notes or formulas." })
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex justify-between gap-3", children: [
                            /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-colors", children: "Color cells by sync status" }),
                            /* @__PURE__ */ jsxRuntime.jsx(
                              ui.Switch,
                              {
                                id: "sheets-colors",
                                checked: draft.colorSyncStatus,
                                onCheckedChange: (colorSyncStatus) => update({ colorSyncStatus })
                              }
                            )
                          ] }),
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", className: "mt-1 text-ui-fg-subtle", children: "Color price, quantity and sync status separately. Green means synced, red means failed, and amber means pending, different or partially synced." })
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-mode", children: "Sync direction" }),
                          /* @__PURE__ */ jsxRuntime.jsxs(
                            ui.Select,
                            {
                              value: draft.twoWay ? "two" : "one",
                              onValueChange: (mode) => update({ twoWay: mode === "two" }),
                              children: [
                                /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Trigger, { id: "sheets-mode", children: /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Value, {}) }),
                                /* @__PURE__ */ jsxRuntime.jsxs(ui.Select.Content, { children: [
                                  /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Item, { value: "two", children: "Two-way" }),
                                  /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Item, { value: "one", children: "Sheet to Store" })
                                ] })
                              ]
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-location", children: "Stock location" }),
                          /* @__PURE__ */ jsxRuntime.jsxs(
                            ui.Select,
                            {
                              required: true,
                              value: draft.locationId,
                              onValueChange: (locationId) => update({ locationId }),
                              children: [
                                /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Trigger, { id: "sheets-location", children: /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Value, { placeholder: "Select location" }) }),
                                /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Content, { children: settings.locations.map((l) => /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Item, { value: l.id, children: l.name }, l.id)) })
                              ]
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                          /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-currency", children: "Price currency" }),
                          /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Input,
                            {
                              id: "sheets-currency",
                              required: true,
                              minLength: 3,
                              maxLength: 3,
                              pattern: "[A-Za-z]{3}",
                              value: draft.currencyCode,
                              onChange: (e) => update({
                                currencyCode: e.target.value.toUpperCase()
                              })
                            }
                          )
                        ] }),
                        /* @__PURE__ */ jsxRuntime.jsxs("fieldset", { className: "space-y-2", children: [
                          /* @__PURE__ */ jsxRuntime.jsx("legend", { className: "txt-compact-small-plus", children: "Sheet column mapping" }),
                          !settings.spreadsheetId ? /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", children: "Connect a worksheet to choose its columns." }) : columnError ? /* @__PURE__ */ jsxRuntime.jsx(ui.Alert, { variant: "error", role: "alert", children: columnError }) : available === null ? /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", role: "status", children: "Loading worksheet columns…" }) : !available.length ? /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", children: "Add text headers to row 1, then refresh the columns." }) : ["SKU", "Price", "Quantity"].map((label, index) => /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                            /* @__PURE__ */ jsxRuntime.jsxs(ui.Label, { htmlFor: "sheets-column-" + index, children: [
                              label,
                              " column"
                            ] }),
                            /* @__PURE__ */ jsxRuntime.jsxs(
                              ui.Select,
                              {
                                value: selectedColumn(index)?.letter ?? "",
                                onValueChange: (letter) => {
                                  const columns = [
                                    ...draft.columns
                                  ];
                                  columns[index] = letter;
                                  const selectedHeaders = [
                                    ...draft.selectedHeaders
                                  ];
                                  selectedHeaders[index] = available.find(
                                    (option) => option.letter === letter
                                  ).header;
                                  update({
                                    columns,
                                    selectedHeaders,
                                    mappingEdited: true
                                  });
                                },
                                children: [
                                  /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Trigger, { id: "sheets-column-" + index, children: /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Value, { placeholder: "Select a worksheet column" }) }),
                                  /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Content, { children: available.map(({ letter, header }) => /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Item, { value: letter, children: header ? letter + " · " + header : letter }, letter)) })
                                ]
                              }
                            )
                          ] }, label)),
                          available && !columnError && /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                            /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-serial-column", children: "Serial number column (optional)" }),
                            /* @__PURE__ */ jsxRuntime.jsxs(
                              ui.Select,
                              {
                                value: draft.serialColumn?.letter ?? "none",
                                onValueChange: (letter) => update({
                                  serialColumn: available.find(
                                    (c) => c.letter === letter
                                  ) ?? null,
                                  serialEdited: true
                                }),
                                children: [
                                  /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Trigger, { id: "sheets-serial-column", children: /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Value, { placeholder: "Select a worksheet column" }) }),
                                  /* @__PURE__ */ jsxRuntime.jsxs(ui.Select.Content, { children: [
                                    /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Item, { value: "none", children: "Not mapped" }),
                                    available.filter((c) => c.header.trim()).map(({ letter, header }) => /* @__PURE__ */ jsxRuntime.jsx(
                                      ui.Select.Item,
                                      {
                                        value: letter,
                                        disabled: draft.columns.includes(letter) || draft.statusColumn?.letter === letter,
                                        children: letter + " · " + header
                                      },
                                      letter
                                    ))
                                  ] })
                                ]
                              }
                            ),
                            /* @__PURE__ */ jsxRuntime.jsx(
                              ui.Text,
                              {
                                size: "small",
                                className: "mt-1 text-ui-fg-subtle",
                                children: "Sync replaces this column with numbers starting at 1 in sheet order. Rows without a SKU are cleared in this column."
                              }
                            )
                          ] }),
                          available && !columnError && /* @__PURE__ */ jsxRuntime.jsxs("div", { children: [
                            /* @__PURE__ */ jsxRuntime.jsx(ui.Label, { htmlFor: "sheets-status-column", children: "Sync status column" }),
                            /* @__PURE__ */ jsxRuntime.jsxs(
                              ui.Select,
                              {
                                value: draft.statusColumn?.letter ?? "auto",
                                onValueChange: (letter) => update({
                                  statusColumn: statusColumns.find(
                                    (column) => column.letter === letter
                                  ) ?? null,
                                  statusEdited: true
                                }),
                                children: [
                                  /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Trigger, { id: "sheets-status-column", children: /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Value, { placeholder: "Select a worksheet column" }) }),
                                  /* @__PURE__ */ jsxRuntime.jsxs(ui.Select.Content, { children: [
                                    /* @__PURE__ */ jsxRuntime.jsx(ui.Select.Item, { value: "auto", children: "Automatic" }),
                                    statusColumns.map(({ letter, header }) => /* @__PURE__ */ jsxRuntime.jsx(
                                      ui.Select.Item,
                                      {
                                        value: letter,
                                        disabled: draft.columns.includes(letter) || draft.serialColumn?.letter === letter,
                                        children: letter + " · " + (header || "Blank header")
                                      },
                                      letter
                                    ))
                                  ] })
                                ]
                              }
                            )
                          ] }),
                          settings.spreadsheetId && /* @__PURE__ */ jsxRuntime.jsx(
                            ui.Button,
                            {
                              type: "button",
                              variant: "secondary",
                              size: "small",
                              disabled: available === null && !columnError,
                              onClick: () => setReload((value) => value + 1),
                              children: "Refresh columns"
                            }
                          )
                        ] }),
                        (draft.locationId !== settings.locationId || draft.currencyCode.toLowerCase() !== settings.currencyCode) && /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { size: "small", children: "A new location or currency starts a new binding. Use an empty tab for its first Store to Sheet export." })
                      ] }),
                      message && /* @__PURE__ */ jsxRuntime.jsx(ui.Alert, { variant: "success", role: "status", children: message }),
                      error && /* @__PURE__ */ jsxRuntime.jsx(ui.Alert, { variant: "error", role: "alert", children: error })
                    ] }) }),
                    /* @__PURE__ */ jsxRuntime.jsxs(ui.Drawer.Footer, { className: "flex-wrap", children: [
                      /* @__PURE__ */ jsxRuntime.jsx(
                        ui.Button,
                        {
                          type: "button",
                          variant: "secondary",
                          onClick: close,
                          disabled: !!busy,
                          children: "Cancel"
                        }
                      ),
                      connection && /* @__PURE__ */ jsxRuntime.jsx(
                        ui.Button,
                        {
                          type: "button",
                          variant: "secondary",
                          onClick: () => submit("verify"),
                          disabled: !!busy,
                          isLoading: busy === "verify",
                          children: "Test connection"
                        }
                      ),
                      /* @__PURE__ */ jsxRuntime.jsx(
                        ui.Button,
                        {
                          type: "submit",
                          disabled: !!busy,
                          isLoading: busy === "save",
                          children: "Save"
                        }
                      )
                    ] })
                  ]
                }
              )
            ]
          }
        )
      }
    )
  ] });
}
const endpoint = "/admin/google-sheets-sync";
const date = (value) => value ? new Date(value).toLocaleString() : "Never";
function GoogleSheetsSettings() {
  const [state, setState] = react.useState(null);
  const prompt = ui.usePrompt();
  const [tab, setTab] = react.useState("connection");
  const [settings, setSettings] = react.useState(null);
  const [settingsError, setSettingsError] = react.useState("");
  const loadSettings = react.useCallback(async () => {
    try {
      setSettings(await sdk.client.fetch(settingsEndpoint));
      setSettingsError("");
    } catch (e) {
      setSettingsError(
        e instanceof Error ? e.message : "Settings could not be loaded."
      );
    }
  }, []);
  react.useEffect(() => {
    void loadSettings();
  }, [loadSettings]);
  const [error, setError] = react.useState("");
  const [busy, setBusy] = react.useState(null);
  const load = react.useCallback(async () => {
    try {
      const result = await sdk.client.fetch(endpoint);
      setState(result);
      setError("");
    } catch (e) {
      setError(e instanceof Error ? e.message : "Could not load sync status.");
    }
  }, []);
  react.useEffect(() => {
    void load();
  }, [load]);
  const [authorizationMessage, setAuthorizationMessage] = react.useState("");
  react.useEffect(() => {
    const url = new URL(window.location.href);
    const state2 = url.searchParams.get("state");
    if (!state2?.startsWith("sheets.")) return;
    const code = url.searchParams.get("code");
    const denied = url.searchParams.has("error");
    for (const key of [
      "state",
      "code",
      "scope",
      "error",
      "authuser",
      "prompt",
      "hd"
    ])
      url.searchParams.delete(key);
    window.history.replaceState(window.history.state, "", url);
    if (!code || denied) {
      setAuthorizationMessage(
        "Google sign-in was cancelled. Your saved connection was kept."
      );
      return;
    }
    sdk.client.fetch(settingsEndpoint, {
      method: "POST",
      body: { section: "oauth-finish", state: state2, code }
    }).then(async () => {
      await loadSettings();
      await load();
      setAuthorizationMessage(
        "Google account connected and worksheet verified."
      );
    }).catch(
      (e) => setAuthorizationMessage(
        e instanceof Error ? e.message : "Google sign-in failed. Try again."
      )
    );
  }, [load, loadSettings]);
  async function sync(direction, cancelExport) {
    setBusy(direction);
    setError("");
    try {
      setState(
        await sdk.client.fetch(endpoint + "/" + direction, {
          method: "POST",
          body: cancelExport ? { cancelExport } : void 0
        })
      );
    } catch (e) {
      await load();
      setError(e instanceof Error ? e.message : "Sync could not complete.");
    } finally {
      setBusy(null);
    }
  }
  return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex flex-col gap-4", children: [
    /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex flex-wrap items-center justify-between gap-3", children: [
      /* @__PURE__ */ jsxRuntime.jsx(ui.Heading, { level: "h1", children: "Google Sheets Sync" }),
      /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "flex flex-wrap gap-2", children: [
        /* @__PURE__ */ jsxRuntime.jsx(
          ui.Button,
          {
            variant: "secondary",
            disabled: !state?.canPull || !state.initialized || !!busy,
            isLoading: busy === "pull",
            onClick: () => sync("pull"),
            children: "Sheet to Store"
          }
        ),
        /* @__PURE__ */ jsxRuntime.jsx(
          ui.Button,
          {
            disabled: !state?.canPush || !state.configured || !!busy,
            isLoading: busy === "push",
            onClick: () => sync("push"),
            children: "Store to Sheet"
          }
        )
      ] })
    ] }),
    authorizationMessage && /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { role: "status", children: authorizationMessage }),
    error && /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { role: "alert", className: "text-ui-fg-error", children: error }),
    /* @__PURE__ */ jsxRuntime.jsxs(ui.Tabs, { value: tab, onValueChange: setTab, children: [
      /* @__PURE__ */ jsxRuntime.jsxs(ui.Tabs.List, { children: [
        /* @__PURE__ */ jsxRuntime.jsx(ui.Tabs.Trigger, { value: "connection", children: "Connection" }),
        /* @__PURE__ */ jsxRuntime.jsx(ui.Tabs.Trigger, { value: "sync", children: "Sync settings" }),
        /* @__PURE__ */ jsxRuntime.jsx(ui.Tabs.Trigger, { value: "activity", children: "Activity" })
      ] }),
      ["connection", "sync"].map((section) => /* @__PURE__ */ jsxRuntime.jsx(ui.Tabs.Content, { value: section, className: "mt-3", children: settingsError ? /* @__PURE__ */ jsxRuntime.jsxs(ui.Container, { children: [
        /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { role: "alert", children: settingsError }),
        /* @__PURE__ */ jsxRuntime.jsx(ui.Button, { variant: "secondary", onClick: loadSettings, children: "Retry" })
      ] }) : settings ? /* @__PURE__ */ jsxRuntime.jsx(
        SettingsPanel,
        {
          section,
          settings,
          onSave: (v) => {
            setSettings(v);
            void load();
          }
        }
      ) : /* @__PURE__ */ jsxRuntime.jsx(ui.Container, { role: "status", children: "Loading settings…" }) }, section)),
      /* @__PURE__ */ jsxRuntime.jsx(ui.Tabs.Content, { value: "activity", className: "mt-3", children: /* @__PURE__ */ jsxRuntime.jsxs(ui.Container, { className: "flex flex-col gap-y-4", children: [
        /* @__PURE__ */ jsxRuntime.jsx(ui.Heading, { level: "h2", children: "Sync activity" }),
        state && /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { children: !state.automatic ? "Automatic sync is paused. Manual sync is available." : state.twoWay ? "Prices and stock sync both ways. Newly published SKUs are added automatically." : "Sheet edits sync to the store automatically. Use Store to Sheet to export store changes and new SKUs." }),
        state ? /* @__PURE__ */ jsxRuntime.jsxs(jsxRuntime.Fragment, { children: [
          /* @__PURE__ */ jsxRuntime.jsxs(ui.Text, { children: [
            state.rows,
            " ",
            state.rows === 1 ? "SKU" : "SKUs",
            " · Last push",
            " ",
            date(state.lastPush),
            " · Last sheet read",
            " ",
            date(state.lastRead)
          ] }),
          state.lastError && /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { role: "alert", children: state.lastError }),
          state.pendingExport && state.canPush && /* @__PURE__ */ jsxRuntime.jsx(
            ui.Button,
            {
              variant: "secondary",
              disabled: !!busy,
              onClick: async () => {
                const pending = state.pendingExport;
                if (pending && await prompt({
                  title: "Abandon pending export?",
                  description: "Keep the current sheet edits and discard the pending export. If Google already applied it, sync will finish recording it.",
                  confirmText: "Abandon export",
                  cancelText: "Keep export"
                }))
                  await sync("push", pending);
              },
              children: "Abandon pending export"
            }
          ),
          state.backup && /* @__PURE__ */ jsxRuntime.jsxs(ui.Text, { children: [
            "Review values preserved in the tab “",
            state.backup,
            "”."
          ] }),
          state.issues.length > 0 && /* @__PURE__ */ jsxRuntime.jsx("div", { className: "overflow-x-auto", children: /* @__PURE__ */ jsxRuntime.jsxs(ui.Table, { children: [
            /* @__PURE__ */ jsxRuntime.jsx(ui.Table.Header, { children: /* @__PURE__ */ jsxRuntime.jsxs(ui.Table.Row, { children: [
              /* @__PURE__ */ jsxRuntime.jsx(ui.Table.HeaderCell, { children: "SKU" }),
              /* @__PURE__ */ jsxRuntime.jsx(ui.Table.HeaderCell, { children: "Field" }),
              /* @__PURE__ */ jsxRuntime.jsx(ui.Table.HeaderCell, { children: "Issue" })
            ] }) }),
            /* @__PURE__ */ jsxRuntime.jsx(ui.Table.Body, { children: state.issues.map((issue, i) => /* @__PURE__ */ jsxRuntime.jsxs(ui.Table.Row, { children: [
              /* @__PURE__ */ jsxRuntime.jsx(ui.Table.Cell, { children: issue.sku || "Missing SKU" }),
              /* @__PURE__ */ jsxRuntime.jsx(ui.Table.Cell, { children: issue.field || "Row" }),
              /* @__PURE__ */ jsxRuntime.jsx(ui.Table.Cell, { children: issue.message })
            ] }, i)) })
          ] }) })
        ] }) : !error && /* @__PURE__ */ jsxRuntime.jsx(ui.Text, { children: "Loading sync status…" }),
        /* @__PURE__ */ jsxRuntime.jsx("div", { children: /* @__PURE__ */ jsxRuntime.jsx(ui.Button, { variant: "secondary", disabled: !!busy, onClick: load, children: "Refresh status" }) })
      ] }) })
    ] })
  ] });
}
const config = adminSdk.defineRouteConfig({ label: "Google Sheets Sync" });
const widgetModule = { widgets: [] };
const routeModule = {
  routes: [
    {
      Component: GoogleSheetsSettings,
      path: "/settings/google-sheets-sync",
      handle: { label: config.label, translationNs: config.translationNs, permissions: config.permissions }
    }
  ]
};
const menuItemModule = {
  menuItems: [
    {
      label: config.label,
      icon: void 0,
      path: "/settings/google-sheets-sync",
      nested: void 0,
      rank: void 0,
      translationNs: void 0,
      permissions: void 0
    }
  ]
};
const formModule = { customFields: {} };
const displayModule = {
  displays: {}
};
const i18nModule = { resources: {} };
const cellRendererModule = {};
const layoutModule = { layouts: [] };
const searchEntityModule = {};
const plugin = {
  widgetModule,
  routeModule,
  menuItemModule,
  formModule,
  displayModule,
  i18nModule,
  cellRendererModule,
  layoutModule,
  searchEntityModule
};
module.exports = plugin;
