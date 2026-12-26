// \0rolldown/runtime.js
var __create = Object.create;
var __defProp = Object.defineProperty;
var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
var __getOwnPropNames = Object.getOwnPropertyNames;
var __getProtoOf = Object.getPrototypeOf;
var __hasOwnProp = Object.prototype.hasOwnProperty;
var __copyProps = (to, from, except, desc) => {
	if (from && typeof from === "object" || typeof from === "function") {
		for (let key of __getOwnPropNames(from)) if (!__hasOwnProp.call(to, key) && key !== except) {
			desc = __getOwnPropDesc(from, key);
			__defProp(to, key, {
				get: desc && desc.get && !desc.configurable ? desc.get : () => from[key],
				enumerable: !desc || desc.enumerable
			});
		}
	}
	return to;
};
var __toESM = (mod, isNodeMode, target) => (target = mod != null ? __create(__getProtoOf(mod)) : {}, __copyProps(isNodeMode || !mod || !mod.__esModule || !__hasOwnProp.call(mod, "default") ? __defProp(target, "default", {
	value: mod,
	enumerable: true
}) : target, mod));
let _medusajs_admin_sdk = require("@medusajs/admin-sdk");
let _medusajs_ui = require("@medusajs/ui");
let react = require("react");
let _medusajs_js_sdk = require("@medusajs/js-sdk");
let react_jsx_runtime = require("react/jsx-runtime");
_medusajs_js_sdk = __toESM(_medusajs_js_sdk);
// src/admin/lib/client.ts
var sdk = new _medusajs_js_sdk.default({
	baseUrl: typeof __BACKEND_URL__ === "string" ? __BACKEND_URL__ : "/",
	auth: {
		type: typeof __AUTH_TYPE__ === "string" ? __AUTH_TYPE__ : "session",
		jwtTokenStorageKey: typeof __JWT_TOKEN_STORAGE_KEY__ === "string" ? __JWT_TOKEN_STORAGE_KEY__ : void 0
	}
});
// src/sync/columns.ts
var defaultColumns = [
	"A",
	"B",
	"C"
];
// src/admin/components/sync-settings.tsx
var settingsEndpoint = "/admin/google-sheets-sync/settings";
function Row({ label, children }) {
	return /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
		className: "grid gap-1 border-t border-ui-border-base px-6 py-3 sm:grid-cols-[minmax(9rem,1fr)_2fr]",
		children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)("dt", {
			className: "text-ui-fg-subtle txt-small",
			children: label
		}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)("dd", {
			className: "min-w-0 break-words txt-small",
			children
		})]
	});
}
var errorText = (e) => e instanceof Error ? e.message : "The request could not be completed.";
function draftOf(settings) {
	return {
		revision: settings.revision,
		mappingEdited: false,
		serialEdited: false,
		serialColumn: settings.serialColumn ?? null,
		statusEdited: false,
		statusColumn: settings.statusColumn ?? null,
		selectedHeaders: settings.headers ?? [
			"",
			"",
			""
		],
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
function SettingsPanel({ section, settings, onSave }) {
	const connection = section === "connection";
	const [draft, setDraft] = (0, react.useState)(null);
	const [initial, setInitial] = (0, react.useState)(null);
	const [busy, setBusy] = (0, react.useState)(null);
	const [message, setMessage] = (0, react.useState)("");
	const [error, setError] = (0, react.useState)("");
	const [available, setAvailable] = (0, react.useState)(null);
	const [statusColumns, setStatusColumns] = (0, react.useState)([]);
	const [columnError, setColumnError] = (0, react.useState)("");
	const [reload, setReload] = (0, react.useState)(0);
	const openRevision = connection ? void 0 : draft?.revision;
	(0, react.useEffect)(() => {
		if (openRevision === void 0 || !settings.spreadsheetId) return;
		let active = true;
		setAvailable(null);
		setColumnError("");
		sdk.client.fetch(settingsEndpoint + "?view=columns").then((result) => {
			if (!active) return;
			if (result.revision !== openRevision) throw new Error("Settings changed. Close this form and reload the page.");
			setAvailable(result.columns);
			setStatusColumns(result.statusColumns);
		}).catch((error) => {
			if (active) setColumnError(errorText(error));
		});
		return () => {
			active = false;
		};
	}, [
		openRevision,
		settings.spreadsheetId,
		reload
	]);
	const form = (0, react.useRef)(null);
	const trigger = (0, react.useRef)(null);
	const prompt = (0, _medusajs_ui.usePrompt)();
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
		})) return;
		setDraft(null);
		setError("");
		setMessage("");
	}
	function update(fields) {
		setDraft((previous) => previous && {
			...previous,
			...fields
		});
		setMessage("");
		setError("");
	}
	function updateWorkbook(value) {
		try {
			const url = new URL(value);
			const id = url.hostname === "docs.google.com" && url.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/)?.[1];
			if (id) {
				const gid = new URLSearchParams(url.hash.slice(1)).get("gid") ?? url.searchParams.get("gid");
				update({
					spreadsheetId: id,
					...gid !== null ? { sheetId: gid } : {}
				});
				return;
			}
		} catch {}
		update({ spreadsheetId: value });
	}
	function selectedColumn(index) {
		return available?.find((option) => option.letter === draft?.columns[index] && option.header === draft.selectedHeaders[index]);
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
				const { url } = await sdk.client.fetch(settingsEndpoint, {
					method: "POST",
					body: {
						...body,
						section: "oauth-start",
						serviceAccountJson: void 0
					}
				});
				window.location.assign(url);
				return;
			}
			if (action === "verify") {
				const result = await sdk.client.fetch(settingsEndpoint + "/verify", {
					method: "POST",
					body
				});
				setMessage("Verified editor access to " + result.tabName + " at " + new Date(result.verifiedAt).toLocaleString() + ".");
			} else {
				onSave(await sdk.client.fetch(settingsEndpoint, {
					method: "POST",
					body
				}));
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
		})) return;
		setBusy("disconnect");
		try {
			onSave(await sdk.client.fetch(settingsEndpoint, {
				method: "POST",
				body: {
					section: "disconnect",
					revision: draft.revision
				}
			}));
			setDraft(null);
			setMessage("Google credential removed.");
		} catch (e) {
			setError(errorText(e));
		} finally {
			setBusy(null);
		}
	}
	return /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Container, {
		className: "divide-y p-0",
		children: [
			/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
				className: "flex items-center justify-between gap-3 px-6 py-4",
				children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Heading, {
					level: "h2",
					children: connection ? "Google Sheets connection" : "Synchronization"
				}), settings.canManage && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
					ref: trigger,
					variant: "secondary",
					size: "small",
					onClick: begin,
					children: connection ? "Edit connection" : "Edit sync settings"
				})]
			}),
			/* @__PURE__ */ (0, react_jsx_runtime.jsx)("dl", { children: connection ? /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(react_jsx_runtime.Fragment, { children: [
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Workbook",
					children: url ? /* @__PURE__ */ (0, react_jsx_runtime.jsx)("a", {
						className: "text-ui-fg-interactive underline",
						href: url,
						target: "_blank",
						rel: "noreferrer",
						children: settings.spreadsheetId
					}) : "Not configured"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(Row, {
					label: "Worksheet",
					children: [
						settings.tabName ? settings.tabName + " · " : "",
						"Tab ID",
						" ",
						settings.sheetId
					]
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Google authorization",
					children: settings.googleAccountConnected ? "Connected with Google sign-in" : settings.serviceAccountEmail || "No Google account connected"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Edit notification endpoint",
					children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)("code", { children: "/hooks/google-sheets-sync" })
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Webhook secret",
					children: settings.webhookConfigured ? "Configured" : "Not configured"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Last verified on save",
					children: settings.verifiedAt ? new Date(settings.verifiedAt).toLocaleString() : "No saved verification yet"
				})
			] }) : /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(react_jsx_runtime.Fragment, { children: [
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Automatic sync",
					children: settings.automatic ? "Enabled" : "Paused"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Row order",
					children: settings.sortBySku ? "SKU (A–Z)" : "Keep sheet order"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Blank rows",
					children: settings.removeBlankRows ? "Remove" : "Keep"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Sync colors",
					children: settings.colorSyncStatus ? "Enabled" : "Off"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Direction",
					children: settings.twoWay ? "Two-way" : "Sheet to Store"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Stock location",
					children: location
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Price currency",
					children: settings.currencyCode.toUpperCase()
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Sheet columns",
					children: (settings.headers || [
						"SKU",
						"Price (" + settings.currencyCode.toUpperCase() + ")",
						settings.locationId ? location + " (Qty)" : "Location (Qty)"
					]).map((header, i) => (settings.columns ?? defaultColumns)[i] + " · " + header).join(" / ")
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Serial number column",
					children: settings.serialColumn ? settings.serialColumn.letter + " · " + settings.serialColumn.header : "Not mapped"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Sync status column",
					children: settings.statusColumn ? settings.statusColumn.letter + " · " + (settings.statusColumn.header || "Sync status") : "Automatic"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)(Row, {
					label: "Scheduled check",
					children: "Every minute"
				})
			] }) }),
			!draft && message && /* @__PURE__ */ (0, react_jsx_runtime.jsx)("div", {
				role: "status",
				className: "px-6 py-3 txt-small text-ui-fg-subtle",
				children: message
			}),
			/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Drawer, {
				open: !!draft,
				onOpenChange: (v) => {
					if (!v) close();
				},
				children: /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Drawer.Content, {
					onEscapeKeyDown: (e) => {
						e.preventDefault();
						close();
					},
					onCloseAutoFocus: (e) => {
						e.preventDefault();
						trigger.current?.focus();
					},
					children: [/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Drawer.Header, { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Drawer.Title, { children: connection ? "Edit connection" : "Edit sync settings" }), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Drawer.Description, {
						className: "sr-only",
						children: connection ? "Connect a Google spreadsheet and manage its credentials." : "Configure automatic updates, stock location and price currency."
					})] }), draft && /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("form", {
						className: "flex min-h-0 flex-1 flex-col",
						ref: form,
						onSubmit: (e) => {
							e.preventDefault();
							submit("save");
						},
						children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Drawer.Body, {
							className: "overflow-y-auto",
							children: /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("fieldset", {
								disabled: !!busy,
								className: "flex flex-col gap-5",
								children: [
									connection ? /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(react_jsx_runtime.Fragment, { children: [
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
											htmlFor: "sheets-book",
											children: "Spreadsheet ID or URL"
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Input, {
											id: "sheets-book",
											required: true,
											value: draft.spreadsheetId,
											onChange: (e) => updateWorkbook(e.target.value)
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
											htmlFor: "sheets-tab",
											children: "Tab ID (gid)"
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Input, {
											id: "sheets-tab",
											required: true,
											type: "number",
											min: "0",
											max: "2147483647",
											step: "1",
											value: draft.sheetId,
											onChange: (e) => update({ sheetId: e.target.value })
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
											className: "flex flex-wrap gap-2",
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
												type: "button",
												variant: "secondary",
												disabled: !settings.oauthEnabled || !!busy,
												isLoading: busy === "oauth",
												onClick: () => submit("oauth"),
												children: "Sign in with Google"
											}), (settings.serviceAccountEmail || settings.googleAccountConnected) && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
												type: "button",
												variant: "secondary",
												disabled: !!busy,
												onClick: disconnect,
												children: settings.serviceAccountEmail ? "Remove saved JSON" : "Disconnect Google account"
											})]
										}),
										/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
											size: "small",
											children: settings.oauthEnabled ? "Google sign-in verifies and saves this workbook. It replaces the current credential after verification." : "Google sign-in requires a web OAuth client configured on the server."
										}),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
												htmlFor: "sheets-account",
												children: settings.serviceAccountEmail ? "Replace service-account JSON" : "Upload service-account JSON"
											}),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Input, {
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
											}),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
												size: "small",
												className: "mt-1 text-ui-fg-subtle",
												children: settings.serviceAccountEmail ? "Leave empty to keep the current credentials." : "Choose the JSON key for the service account with editor access to this workbook."
											})
										] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
												htmlFor: "sheets-secret",
												children: "Replace webhook secret"
											}),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Input, {
												id: "sheets-secret",
												type: "password",
												minLength: 32,
												maxLength: 1024,
												autoComplete: "new-password",
												value: draft.webhookSecret,
												onChange: (e) => update({ webhookSecret: e.target.value })
											}),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
												size: "small",
												className: "mt-1 text-ui-fg-subtle",
												children: "Use the same secret in Apps Script. Leave empty to keep the current secret."
											})
										] })
									] }) : /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(react_jsx_runtime.Fragment, { children: [
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
											className: "flex justify-between gap-3",
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
												htmlFor: "sheets-auto",
												children: "Automatic sync"
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Switch, {
												id: "sheets-auto",
												checked: draft.automatic,
												onCheckedChange: (automatic) => update({ automatic })
											})]
										}),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
											className: "flex justify-between gap-3",
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
												htmlFor: "sheets-sort-sku",
												children: "Sort rows by SKU (A–Z)"
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Switch, {
												id: "sheets-sort-sku",
												checked: draft.sortBySku,
												onCheckedChange: (sortBySku) => update({ sortBySku })
											})]
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
											size: "small",
											className: "mt-1 text-ui-fg-subtle",
											children: "After each sync, sort complete rows by the mapped SKU column. The header stays in place. Map a serial number column below to renumber the sorted rows."
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
											className: "flex justify-between gap-3",
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
												htmlFor: "sheets-remove-blanks",
												children: "Remove blank rows"
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Switch, {
												id: "sheets-remove-blanks",
												checked: draft.removeBlankRows,
												onCheckedChange: (removeBlankRows) => update({ removeBlankRows })
											})]
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
											size: "small",
											className: "mt-1 text-ui-fg-subtle",
											children: "Delete empty rows in the data and rows containing only a mapped serial number. Keep rows with notes or formulas."
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
											className: "flex justify-between gap-3",
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
												htmlFor: "sheets-colors",
												children: "Color cells by sync status"
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Switch, {
												id: "sheets-colors",
												checked: draft.colorSyncStatus,
												onCheckedChange: (colorSyncStatus) => update({ colorSyncStatus })
											})]
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
											size: "small",
											className: "mt-1 text-ui-fg-subtle",
											children: "Color price, quantity and sync status separately. Green means synced, red means failed, and amber means pending, different or partially synced."
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
											htmlFor: "sheets-mode",
											children: "Sync direction"
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select, {
											value: draft.twoWay ? "two" : "one",
											onValueChange: (mode) => update({ twoWay: mode === "two" }),
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Trigger, {
												id: "sheets-mode",
												children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Value, {})
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select.Content, { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
												value: "two",
												children: "Two-way"
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
												value: "one",
												children: "Sheet to Store"
											})] })]
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
											htmlFor: "sheets-location",
											children: "Stock location"
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select, {
											required: true,
											value: draft.locationId,
											onValueChange: (locationId) => update({ locationId }),
											children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Trigger, {
												id: "sheets-location",
												children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Value, { placeholder: "Select location" })
											}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Content, { children: settings.locations.map((l) => /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
												value: l.id,
												children: l.name
											}, l.id)) })]
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
											htmlFor: "sheets-currency",
											children: "Price currency"
										}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Input, {
											id: "sheets-currency",
											required: true,
											minLength: 3,
											maxLength: 3,
											pattern: "[A-Za-z]{3}",
											value: draft.currencyCode,
											onChange: (e) => update({ currencyCode: e.target.value.toUpperCase() })
										})] }),
										/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("fieldset", {
											className: "space-y-2",
											children: [
												/* @__PURE__ */ (0, react_jsx_runtime.jsx)("legend", {
													className: "txt-compact-small-plus",
													children: "Sheet column mapping"
												}),
												!settings.spreadsheetId ? /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
													size: "small",
													children: "Connect a worksheet to choose its columns."
												}) : columnError ? /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Alert, {
													variant: "error",
													role: "alert",
													children: columnError
												}) : available === null ? /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
													size: "small",
													role: "status",
													children: "Loading worksheet columns…"
												}) : !available.length ? /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
													size: "small",
													children: "Add text headers to row 1, then refresh the columns."
												}) : [
													"SKU",
													"Price",
													"Quantity"
												].map((label, index) => /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Label, {
													htmlFor: "sheets-column-" + index,
													children: [label, " column"]
												}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select, {
													value: selectedColumn(index)?.letter ?? "",
													onValueChange: (letter) => {
														const columns = [...draft.columns];
														columns[index] = letter;
														const selectedHeaders = [...draft.selectedHeaders];
														selectedHeaders[index] = available.find((option) => option.letter === letter).header;
														update({
															columns,
															selectedHeaders,
															mappingEdited: true
														});
													},
													children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Trigger, {
														id: "sheets-column-" + index,
														children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Value, { placeholder: "Select a worksheet column" })
													}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Content, { children: available.map(({ letter, header }) => /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
														value: letter,
														children: header ? letter + " · " + header : letter
													}, letter)) })]
												})] }, label)),
												available && !columnError && /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [
													/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
														htmlFor: "sheets-serial-column",
														children: "Serial number column (optional)"
													}),
													/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select, {
														value: draft.serialColumn?.letter ?? "none",
														onValueChange: (letter) => update({
															serialColumn: available.find((c) => c.letter === letter) ?? null,
															serialEdited: true
														}),
														children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Trigger, {
															id: "sheets-serial-column",
															children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Value, { placeholder: "Select a worksheet column" })
														}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select.Content, { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
															value: "none",
															children: "Not mapped"
														}), available.filter((c) => c.header.trim()).map(({ letter, header }) => /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
															value: letter,
															disabled: draft.columns.includes(letter) || draft.statusColumn?.letter === letter,
															children: letter + " · " + header
														}, letter))] })]
													}),
													/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
														size: "small",
														className: "mt-1 text-ui-fg-subtle",
														children: "Sync replaces this column with numbers starting at 1 in sheet order. Rows without a SKU are cleared in this column."
													})
												] }),
												available && !columnError && /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Label, {
													htmlFor: "sheets-status-column",
													children: "Sync status column"
												}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select, {
													value: draft.statusColumn?.letter ?? "auto",
													onValueChange: (letter) => update({
														statusColumn: statusColumns.find((column) => column.letter === letter) ?? null,
														statusEdited: true
													}),
													children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Trigger, {
														id: "sheets-status-column",
														children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Value, { placeholder: "Select a worksheet column" })
													}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Select.Content, { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
														value: "auto",
														children: "Automatic"
													}), statusColumns.map(({ letter, header }) => /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Select.Item, {
														value: letter,
														disabled: draft.columns.includes(letter) || draft.serialColumn?.letter === letter,
														children: letter + " · " + (header || "Blank header")
													}, letter))] })]
												})] }),
												settings.spreadsheetId && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
													type: "button",
													variant: "secondary",
													size: "small",
													disabled: available === null && !columnError,
													onClick: () => setReload((value) => value + 1),
													children: "Refresh columns"
												})
											]
										}),
										(draft.locationId !== settings.locationId || draft.currencyCode.toLowerCase() !== settings.currencyCode) && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
											size: "small",
											children: "A new location or currency starts a new binding. Use an empty tab for its first Store to Sheet export."
										})
									] }),
									message && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Alert, {
										variant: "success",
										role: "status",
										children: message
									}),
									error && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Alert, {
										variant: "error",
										role: "alert",
										children: error
									})
								]
							})
						}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Drawer.Footer, {
							className: "flex-wrap",
							children: [
								/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
									type: "button",
									variant: "secondary",
									onClick: close,
									disabled: !!busy,
									children: "Cancel"
								}),
								connection && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
									type: "button",
									variant: "secondary",
									onClick: () => submit("verify"),
									disabled: !!busy,
									isLoading: busy === "verify",
									children: "Test connection"
								}),
								/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
									type: "submit",
									disabled: !!busy,
									isLoading: busy === "save",
									children: "Save"
								})
							]
						})]
					})]
				})
			})
		]
	});
}
// src/admin/routes/settings/google-sheets-sync/page.tsx
var endpoint = "/admin/google-sheets-sync";
var date = (value) => value ? new Date(value).toLocaleString() : "Never";
function GoogleSheetsSettings() {
	const [state, setState] = (0, react.useState)(null);
	const prompt = (0, _medusajs_ui.usePrompt)();
	const [tab, setTab] = (0, react.useState)("connection");
	const [settings, setSettings] = (0, react.useState)(null);
	const [settingsError, setSettingsError] = (0, react.useState)("");
	const loadSettings = (0, react.useCallback)(async () => {
		try {
			setSettings(await sdk.client.fetch(settingsEndpoint));
			setSettingsError("");
		} catch (e) {
			setSettingsError(e instanceof Error ? e.message : "Settings could not be loaded.");
		}
	}, []);
	(0, react.useEffect)(() => {
		loadSettings();
	}, [loadSettings]);
	const [error, setError] = (0, react.useState)("");
	const [busy, setBusy] = (0, react.useState)(null);
	const load = (0, react.useCallback)(async () => {
		try {
			const result = await sdk.client.fetch(endpoint);
			setState(result);
			setError("");
		} catch (e) {
			setError(e instanceof Error ? e.message : "Could not load sync status.");
		}
	}, []);
	(0, react.useEffect)(() => {
		load();
	}, [load]);
	const [authorizationMessage, setAuthorizationMessage] = (0, react.useState)("");
	(0, react.useEffect)(() => {
		const url = new URL(window.location.href);
		const state = url.searchParams.get("state");
		if (!state?.startsWith("sheets.")) return;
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
		]) url.searchParams.delete(key);
		window.history.replaceState(window.history.state, "", url);
		if (!code || denied) {
			setAuthorizationMessage("Google sign-in was cancelled. Your saved connection was kept.");
			return;
		}
		sdk.client.fetch(settingsEndpoint, {
			method: "POST",
			body: {
				section: "oauth-finish",
				state,
				code
			}
		}).then(async () => {
			await loadSettings();
			await load();
			setAuthorizationMessage("Google account connected and worksheet verified.");
		}).catch((e) => setAuthorizationMessage(e instanceof Error ? e.message : "Google sign-in failed. Try again."));
	}, [load, loadSettings]);
	async function sync(direction, cancelExport) {
		setBusy(direction);
		setError("");
		try {
			setState(await sdk.client.fetch(endpoint + "/" + direction, {
				method: "POST",
				body: cancelExport ? { cancelExport } : void 0
			}));
		} catch (e) {
			await load();
			setError(e instanceof Error ? e.message : "Sync could not complete.");
		} finally {
			setBusy(null);
		}
	}
	return /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
		className: "flex flex-col gap-4",
		children: [
			/* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
				className: "flex flex-wrap items-center justify-between gap-3",
				children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Heading, {
					level: "h1",
					children: "Google Sheets Sync"
				}), /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
					className: "flex flex-wrap gap-2",
					children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
						variant: "secondary",
						disabled: !state?.canPull || !state.initialized || !!busy,
						isLoading: busy === "pull",
						onClick: () => sync("pull"),
						children: "Sheet to Store"
					}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
						disabled: !state?.canPush || !state.configured || !!busy,
						isLoading: busy === "push",
						onClick: () => sync("push"),
						children: "Store to Sheet"
					})]
				})]
			}),
			authorizationMessage && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
				role: "status",
				children: authorizationMessage
			}),
			error && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
				role: "alert",
				className: "text-ui-fg-error",
				children: error
			}),
			/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Tabs, {
				value: tab,
				onValueChange: setTab,
				children: [
					/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Tabs.List, { children: [
						/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Tabs.Trigger, {
							value: "connection",
							children: "Connection"
						}),
						/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Tabs.Trigger, {
							value: "sync",
							children: "Sync settings"
						}),
						/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Tabs.Trigger, {
							value: "activity",
							children: "Activity"
						})
					] }),
					["connection", "sync"].map((section) => /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Tabs.Content, {
						value: section,
						className: "mt-3",
						children: settingsError ? /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Container, { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
							role: "alert",
							children: settingsError
						}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
							variant: "secondary",
							onClick: loadSettings,
							children: "Retry"
						})] }) : settings ? /* @__PURE__ */ (0, react_jsx_runtime.jsx)(SettingsPanel, {
							section,
							settings,
							onSave: (v) => {
								setSettings(v);
								load();
							}
						}) : /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Container, {
							role: "status",
							children: "Loading settings…"
						})
					}, section)),
					/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Tabs.Content, {
						value: "activity",
						className: "mt-3",
						children: /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Container, {
							className: "flex flex-col gap-y-4",
							children: [
								/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Heading, {
									level: "h2",
									children: "Sync activity"
								}),
								state && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, { children: !state.automatic ? "Automatic sync is paused. Manual sync is available." : state.twoWay ? "Prices and stock sync both ways. Newly published SKUs are added automatically." : "Sheet edits sync to the store automatically. Use Store to Sheet to export store changes and new SKUs." }),
								state ? /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(react_jsx_runtime.Fragment, { children: [
									/* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Text, { children: [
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
									state.lastError && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, {
										role: "alert",
										children: state.lastError
									}),
									state.pendingExport && state.canPush && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
										variant: "secondary",
										disabled: !!busy,
										onClick: async () => {
											const pending = state.pendingExport;
											if (pending && await prompt({
												title: "Abandon pending export?",
												description: "Keep the current sheet edits and discard the pending export. If Google already applied it, sync will finish recording it.",
												confirmText: "Abandon export",
												cancelText: "Keep export"
											})) await sync("push", pending);
										},
										children: "Abandon pending export"
									}),
									state.backup && /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Text, { children: [
										"Review values preserved in the tab “",
										state.backup,
										"”."
									] }),
									state.issues.length > 0 && /* @__PURE__ */ (0, react_jsx_runtime.jsx)("div", {
										className: "overflow-x-auto",
										children: /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Table, { children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.Header, { children: /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Table.Row, { children: [
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.HeaderCell, { children: "SKU" }),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.HeaderCell, { children: "Field" }),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.HeaderCell, { children: "Issue" })
										] }) }), /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.Body, { children: state.issues.map((issue, i) => /* @__PURE__ */ (0, react_jsx_runtime.jsxs)(_medusajs_ui.Table.Row, { children: [
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.Cell, { children: issue.sku || "Missing SKU" }),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.Cell, { children: issue.field || "Row" }),
											/* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Table.Cell, { children: issue.message })
										] }, i)) })] })
									})
								] }) : !error && /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Text, { children: "Loading sync status…" }),
								/* @__PURE__ */ (0, react_jsx_runtime.jsx)("div", { children: /* @__PURE__ */ (0, react_jsx_runtime.jsx)(_medusajs_ui.Button, {
									variant: "secondary",
									disabled: !!busy,
									onClick: load,
									children: "Refresh status"
								}) })
							]
						})
					})
				]
			})
		]
	});
}
var config = (0, _medusajs_admin_sdk.defineRouteConfig)({ label: "Google Sheets Sync" });
// node_modules/@medusajs/admin-shared/dist/index.mjs
var PRODUCT_CUSTOM_FIELD_MODEL = "product";
var PRODUCT_CUSTOM_FIELD_FORM_ZONES = [
	"create",
	"edit",
	"organize",
	"attributes"
];
var PRODUCT_CUSTOM_FIELD_CREATE_FORM_TABS = ["general", "organize"];
var PRODUCT_CUSTOM_FIELD_FORM_TABS = [...PRODUCT_CUSTOM_FIELD_CREATE_FORM_TABS];
var PRODUCT_CUSTOM_FIELD_DISPLAY_ZONES = [
	"general",
	"organize",
	"attributes"
];
var PRODUCT_CUSTOM_FIELD_LINK_PATHS = [`${PRODUCT_CUSTOM_FIELD_MODEL}.$link`];
var PRODUCT_CUSTOM_FIELD_FORM_CONFIG_PATHS = [...PRODUCT_CUSTOM_FIELD_FORM_ZONES.map((form) => `${PRODUCT_CUSTOM_FIELD_MODEL}.${form}.$config`)];
var PRODUCT_CUSTOM_FIELD_FORM_FIELD_PATHS = [...PRODUCT_CUSTOM_FIELD_FORM_ZONES.flatMap((form) => {
	return form === "create" ? PRODUCT_CUSTOM_FIELD_CREATE_FORM_TABS.map((tab) => `${PRODUCT_CUSTOM_FIELD_MODEL}.${form}.${tab}.$field`) : [`${PRODUCT_CUSTOM_FIELD_MODEL}.${form}.$field`];
})];
var PRODUCT_CUSTOM_FIELD_DISPLAY_PATHS = [...PRODUCT_CUSTOM_FIELD_DISPLAY_ZONES.map((id) => `${PRODUCT_CUSTOM_FIELD_MODEL}.${id}.$display`)];
[...PRODUCT_CUSTOM_FIELD_DISPLAY_ZONES];
[...PRODUCT_CUSTOM_FIELD_FORM_ZONES];
[...PRODUCT_CUSTOM_FIELD_FORM_TABS];
[...PRODUCT_CUSTOM_FIELD_FORM_CONFIG_PATHS];
[...PRODUCT_CUSTOM_FIELD_FORM_FIELD_PATHS];
[...PRODUCT_CUSTOM_FIELD_DISPLAY_PATHS];
[...PRODUCT_CUSTOM_FIELD_LINK_PATHS];
var LEGACY_ORDER_INJECTION_ZONES = [
	"order.details.before",
	"order.details.after",
	"order.details.side.before",
	"order.details.side.after",
	"order.list.before",
	"order.list.after"
];
var ORDER_INJECTION_ZONES = [
	"order.details",
	"order.details.side",
	"order.list"
];
var LEGACY_CUSTOMER_INJECTION_ZONES = [
	"customer.details.before",
	"customer.details.after",
	"customer.details.side.before",
	"customer.details.side.after",
	"customer.list.before",
	"customer.list.after"
];
var CUSTOMER_INJECTION_ZONES = [
	"customer.details",
	"customer.details.side",
	"customer.list"
];
var LEGACY_CUSTOMER_GROUP_INJECTION_ZONES = [
	"customer_group.details.before",
	"customer_group.details.after",
	"customer_group.list.before",
	"customer_group.list.after"
];
var CUSTOMER_GROUP_INJECTION_ZONES = ["customer_group.details", "customer_group.list"];
var LEGACY_PRODUCT_INJECTION_ZONES = [
	"product.details.before",
	"product.details.after",
	"product.list.before",
	"product.list.after",
	"product.details.side.before",
	"product.details.side.after"
];
var PRODUCT_INJECTION_ZONES = [
	"product.details",
	"product.list",
	"product.details.side"
];
var LEGACY_PRODUCT_VARIANT_INJECTION_ZONES = [
	"product_variant.details.before",
	"product_variant.details.after",
	"product_variant.details.side.before",
	"product_variant.details.side.after"
];
var PRODUCT_VARIANT_INJECTION_ZONES = ["product_variant.details", "product_variant.details.side"];
var LEGACY_PRODUCT_COLLECTION_INJECTION_ZONES = [
	"product_collection.details.before",
	"product_collection.details.after",
	"product_collection.list.before",
	"product_collection.list.after"
];
var PRODUCT_COLLECTION_INJECTION_ZONES = ["product_collection.details", "product_collection.list"];
var LEGACY_PRODUCT_CATEGORY_INJECTION_ZONES = [
	"product_category.details.before",
	"product_category.details.after",
	"product_category.details.side.before",
	"product_category.details.side.after",
	"product_category.list.before",
	"product_category.list.after"
];
var PRODUCT_CATEGORY_INJECTION_ZONES = [
	"product_category.details",
	"product_category.details.side",
	"product_category.list"
];
var LEGACY_PRODUCT_OPTION_INJECTION_ZONES = [
	"product_option.details.before",
	"product_option.details.after",
	"product_option.details.side.before",
	"product_option.details.side.after",
	"product_option.list.before",
	"product_option.list.after"
];
var PRODUCT_OPTION_INJECTION_ZONES = ["product_option.details", "product_option.list"];
var LEGACY_PRODUCT_OPTION_VALUE_INJECTION_ZONES = ["product_option_value.details.before", "product_option_value.details.after"];
var PRODUCT_OPTION_VALUE_INJECTION_ZONES = ["product_option_value.details"];
var LEGACY_SHIPPING_OPTION_TYPE_INJECTION_ZONES = [
	"shipping_option_type.details.before",
	"shipping_option_type.details.after",
	"shipping_option_type.list.before",
	"shipping_option_type.list.after"
];
var SHIPPING_OPTION_TYPE_INJECTION_ZONES = ["shipping_option_type.details", "shipping_option_type.list"];
var LEGACY_PRODUCT_TYPE_INJECTION_ZONES = [
	"product_type.details.before",
	"product_type.details.after",
	"product_type.list.before",
	"product_type.list.after"
];
var PRODUCT_TYPE_INJECTION_ZONES = ["product_type.details", "product_type.list"];
var LEGACY_PRODUCT_TAG_INJECTION_ZONES = [
	"product_tag.details.before",
	"product_tag.details.after",
	"product_tag.list.before",
	"product_tag.list.after"
];
var PRODUCT_TAG_INJECTION_ZONES = ["product_tag.details", "product_tag.list"];
var LEGACY_PRICE_LIST_INJECTION_ZONES = [
	"price_list.details.before",
	"price_list.details.after",
	"price_list.details.side.before",
	"price_list.details.side.after",
	"price_list.list.before",
	"price_list.list.after"
];
var PRICE_LIST_INJECTION_ZONES = [
	"price_list.details",
	"price_list.details.side",
	"price_list.list"
];
var LEGACY_PROMOTION_INJECTION_ZONES = [
	"promotion.details.before",
	"promotion.details.after",
	"promotion.details.side.before",
	"promotion.details.side.after",
	"promotion.list.before",
	"promotion.list.after"
];
var PROMOTION_INJECTION_ZONES = [
	"promotion.details",
	"promotion.details.side",
	"promotion.list"
];
var LEGACY_CAMPAIGN_INJECTION_ZONES = [
	"campaign.details.before",
	"campaign.details.after",
	"campaign.details.side.before",
	"campaign.details.side.after",
	"campaign.list.before",
	"campaign.list.after"
];
var CAMPAIGN_INJECTION_ZONES = [
	"campaign.details",
	"campaign.details.side",
	"campaign.list"
];
var LEGACY_USER_INJECTION_ZONES = [
	"user.details.before",
	"user.details.after",
	"user.list.before",
	"user.list.after"
];
var USER_INJECTION_ZONES = ["user.details", "user.list"];
var LEGACY_STORE_INJECTION_ZONES = ["store.details.before", "store.details.after"];
var STORE_INJECTION_ZONES = ["store.details"];
var LEGACY_PROFILE_INJECTION_ZONES = ["profile.details.before", "profile.details.after"];
var PROFILE_INJECTION_ZONES = ["profile.details"];
var LEGACY_REGION_INJECTION_ZONES = [
	"region.details.before",
	"region.details.after",
	"region.list.before",
	"region.list.after"
];
var REGION_INJECTION_ZONES = ["region.details", "region.list"];
var LEGACY_SHIPPING_PROFILE_INJECTION_ZONES = [
	"shipping_profile.details.before",
	"shipping_profile.details.after",
	"shipping_profile.list.before",
	"shipping_profile.list.after"
];
var SHIPPING_PROFILE_INJECTION_ZONES = ["shipping_profile.details", "shipping_profile.list"];
var LEGACY_LOCATION_INJECTION_ZONES = [
	"location.details.before",
	"location.details.after",
	"location.details.side.before",
	"location.details.side.after",
	"location.list.before",
	"location.list.after",
	"location.list.side.before",
	"location.list.side.after"
];
var LOCATION_INJECTION_ZONES = [
	"location.details",
	"location.details.side",
	"location.list",
	"location.list.side"
];
var LOGIN_INJECTION_ZONES = ["login.before", "login.after"];
var LEGACY_SALES_CHANNEL_INJECTION_ZONES = [
	"sales_channel.details.before",
	"sales_channel.details.after",
	"sales_channel.list.before",
	"sales_channel.list.after"
];
var SALES_CHANNEL_INJECTION_ZONES = ["sales_channel.details", "sales_channel.list"];
var LEGACY_RESERVATION_INJECTION_ZONES = [
	"reservation.details.before",
	"reservation.details.after",
	"reservation.details.side.before",
	"reservation.details.side.after",
	"reservation.list.before",
	"reservation.list.after"
];
var RESERVATION_INJECTION_ZONES = [
	"reservation.details",
	"reservation.details.side",
	"reservation.list"
];
var LEGACY_API_KEY_INJECTION_ZONES = [
	"api_key.details.before",
	"api_key.details.after",
	"api_key.list.before",
	"api_key.list.after"
];
var API_KEY_INJECTION_ZONES = ["api_key.details", "api_key.list"];
var LEGACY_WORKFLOW_INJECTION_ZONES = [
	"workflow.details.before",
	"workflow.details.after",
	"workflow.list.before",
	"workflow.list.after"
];
var WORKFLOW_INJECTION_ZONES = ["workflow.details", "workflow.list"];
var SEARCH_INJECTION_ZONES = ["search.list"];
var LEGACY_TAX_INJECTION_ZONES = [
	"tax.details.before",
	"tax.details.after",
	"tax.list.before",
	"tax.list.after"
];
var TAX_INJECTION_ZONES = ["tax.details", "tax.list"];
var LEGACY_RETURN_REASON_INJECTION_ZONES = ["return_reason.list.before", "return_reason.list.after"];
var RETURN_REASON_INJECTION_ZONES = ["return_reason.list"];
var LEGACY_REFUND_REASON_INJECTION_ZONES = ["refund_reason.list.before", "refund_reason.list.after"];
var REFUND_REASON_INJECTION_ZONES = ["refund_reason.list"];
var LEGACY_INVENTORY_ITEM_INJECTION_ZONES = [
	"inventory_item.details.before",
	"inventory_item.details.after",
	"inventory_item.details.side.before",
	"inventory_item.details.side.after",
	"inventory_item.list.before",
	"inventory_item.list.after"
];
var INVENTORY_ITEM_INJECTION_ZONES = [
	"inventory_item.details",
	"inventory_item.details.side",
	"inventory_item.list"
];
var LEGACY_ROLE_INJECTION_ZONES = [
	"role.details.before",
	"role.details.after",
	"role.list.before",
	"role.list.after"
];
var ROLE_INJECTION_ZONES = ["role.details", "role.list"];
var LEGACY_POLICY_INJECTION_ZONES = [
	"policy.details.before",
	"policy.details.after",
	"policy.list.before",
	"policy.list.after"
];
var POLICY_INJECTION_ZONES = ["policy.details", "policy.list"];
var AUDIT_LOG_INJECTION_ZONES = ["audit_log.details", "audit_log.list"];
var EVENT_INJECTION_ZONES = [
	"event.details",
	"event.list",
	"delivered_event.details"
];
var LEGACY_DRAFT_ORDER_INJECTION_ZONES = [
	"draft_order.details.before",
	"draft_order.details.after",
	"draft_order.details.side.before",
	"draft_order.details.side.after",
	"draft_order.list.before",
	"draft_order.list.after"
];
var DRAFT_ORDER_INJECTION_ZONES = [
	"draft_order.details",
	"draft_order.details.side",
	"draft_order.list"
];
var LEGACY_STORE_CREDIT_ACCOUNT_INJECTION_ZONES = [
	"store_credit_account.details.before",
	"store_credit_account.details.after",
	"store_credit_account.details.side.before",
	"store_credit_account.details.side.after",
	"store_credit_account.list.before",
	"store_credit_account.list.after"
];
var STORE_CREDIT_ACCOUNT_INJECTION_ZONES = [
	"store_credit_account.details",
	"store_credit_account.details.side",
	"store_credit_account.list"
];
var LEGACY_GIFT_CARD_INJECTION_ZONES = [
	"gift_card.details.before",
	"gift_card.details.after",
	"gift_card.details.side.before",
	"gift_card.details.side.after",
	"gift_card.list.before",
	"gift_card.list.after",
	"gift_card.list.side.before",
	"gift_card.list.side.after"
];
var GIFT_CARD_INJECTION_ZONES = [
	"gift_card.details",
	"gift_card.details.side",
	"gift_card.list",
	"gift_card.list.side"
];
var LEGACY_GIFT_CARD_PRODUCT_INJECTION_ZONES = [
	"gift_card_product.details.before",
	"gift_card_product.details.after",
	"gift_card_product.details.side.before",
	"gift_card_product.details.side.after",
	"gift_card_product.list.before",
	"gift_card_product.list.after"
];
var GIFT_CARD_PRODUCT_INJECTION_ZONES = [
	"gift_card_product.details",
	"gift_card_product.details.side",
	"gift_card_product.list"
];
var PROPERTY_LABEL_INJECTION_ZONES = ["property_label.list"];
var TOPBAR_INJECTION_ZONES = ["topbar"];
var SIDEBAR_INJECTION_ZONES = ["sidebar.settings.before"];
[
	...LEGACY_ORDER_INJECTION_ZONES,
	...ORDER_INJECTION_ZONES,
	...LEGACY_CUSTOMER_INJECTION_ZONES,
	...CUSTOMER_INJECTION_ZONES,
	...LEGACY_CUSTOMER_GROUP_INJECTION_ZONES,
	...CUSTOMER_GROUP_INJECTION_ZONES,
	...LEGACY_PRODUCT_INJECTION_ZONES,
	...PRODUCT_INJECTION_ZONES,
	...LEGACY_PRODUCT_VARIANT_INJECTION_ZONES,
	...PRODUCT_VARIANT_INJECTION_ZONES,
	...LEGACY_PRODUCT_COLLECTION_INJECTION_ZONES,
	...PRODUCT_COLLECTION_INJECTION_ZONES,
	...LEGACY_PRODUCT_CATEGORY_INJECTION_ZONES,
	...PRODUCT_CATEGORY_INJECTION_ZONES,
	...LEGACY_PRODUCT_TYPE_INJECTION_ZONES,
	...PRODUCT_TYPE_INJECTION_ZONES,
	...LEGACY_PRODUCT_OPTION_INJECTION_ZONES,
	...PRODUCT_OPTION_INJECTION_ZONES,
	...LEGACY_PRODUCT_OPTION_VALUE_INJECTION_ZONES,
	...PRODUCT_OPTION_VALUE_INJECTION_ZONES,
	...LEGACY_SHIPPING_OPTION_TYPE_INJECTION_ZONES,
	...SHIPPING_OPTION_TYPE_INJECTION_ZONES,
	...LEGACY_PRODUCT_TAG_INJECTION_ZONES,
	...PRODUCT_TAG_INJECTION_ZONES,
	...LEGACY_PRICE_LIST_INJECTION_ZONES,
	...PRICE_LIST_INJECTION_ZONES,
	...LEGACY_PROMOTION_INJECTION_ZONES,
	...PROMOTION_INJECTION_ZONES,
	...LEGACY_USER_INJECTION_ZONES,
	...USER_INJECTION_ZONES,
	...LEGACY_STORE_INJECTION_ZONES,
	...STORE_INJECTION_ZONES,
	...LEGACY_PROFILE_INJECTION_ZONES,
	...PROFILE_INJECTION_ZONES,
	...LEGACY_REGION_INJECTION_ZONES,
	...REGION_INJECTION_ZONES,
	...LEGACY_SHIPPING_PROFILE_INJECTION_ZONES,
	...SHIPPING_PROFILE_INJECTION_ZONES,
	...LEGACY_LOCATION_INJECTION_ZONES,
	...LOCATION_INJECTION_ZONES,
	...LOGIN_INJECTION_ZONES,
	...LEGACY_SALES_CHANNEL_INJECTION_ZONES,
	...SALES_CHANNEL_INJECTION_ZONES,
	...LEGACY_RESERVATION_INJECTION_ZONES,
	...RESERVATION_INJECTION_ZONES,
	...LEGACY_API_KEY_INJECTION_ZONES,
	...API_KEY_INJECTION_ZONES,
	...LEGACY_WORKFLOW_INJECTION_ZONES,
	...WORKFLOW_INJECTION_ZONES,
	...SEARCH_INJECTION_ZONES,
	...LEGACY_CAMPAIGN_INJECTION_ZONES,
	...CAMPAIGN_INJECTION_ZONES,
	...LEGACY_TAX_INJECTION_ZONES,
	...TAX_INJECTION_ZONES,
	...LEGACY_RETURN_REASON_INJECTION_ZONES,
	...RETURN_REASON_INJECTION_ZONES,
	...LEGACY_REFUND_REASON_INJECTION_ZONES,
	...REFUND_REASON_INJECTION_ZONES,
	...LEGACY_INVENTORY_ITEM_INJECTION_ZONES,
	...INVENTORY_ITEM_INJECTION_ZONES,
	...LEGACY_ROLE_INJECTION_ZONES,
	...ROLE_INJECTION_ZONES,
	...LEGACY_POLICY_INJECTION_ZONES,
	...POLICY_INJECTION_ZONES,
	...AUDIT_LOG_INJECTION_ZONES,
	...EVENT_INJECTION_ZONES,
	...LEGACY_DRAFT_ORDER_INJECTION_ZONES,
	...DRAFT_ORDER_INJECTION_ZONES,
	...LEGACY_STORE_CREDIT_ACCOUNT_INJECTION_ZONES,
	...STORE_CREDIT_ACCOUNT_INJECTION_ZONES,
	...LEGACY_GIFT_CARD_INJECTION_ZONES,
	...GIFT_CARD_INJECTION_ZONES,
	...LEGACY_GIFT_CARD_PRODUCT_INJECTION_ZONES,
	...GIFT_CARD_PRODUCT_INJECTION_ZONES,
	...TOPBAR_INJECTION_ZONES,
	...SIDEBAR_INJECTION_ZONES,
	...PROPERTY_LABEL_INJECTION_ZONES
];
var plugin = {
	widgetModule: { widgets: [] },
	routeModule: { routes: [{
		Component: GoogleSheetsSettings,
		path: "/settings/google-sheets-sync",
		handle: {
			label: config.label,
			translationNs: config.translationNs,
			permissions: config.permissions
		}
	}] },
	menuItemModule: { menuItems: [{
		label: config.label,
		icon: void 0,
		path: "/settings/google-sheets-sync",
		nested: void 0,
		rank: void 0,
		translationNs: void 0,
		permissions: void 0
	}] },
	formModule: { customFields: {} },
	displayModule: { displays: {} },
	i18nModule: { resources: {} },
	cellRendererModule: {},
	layoutModule: { layouts: [] },
	searchEntityModule: {}
};
module.exports = plugin;
