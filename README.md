# Medusa Google Sheets Sync

[![CI](https://github.com/abhi1693/medusa-google-sheets-sync/actions/workflows/ci.yml/badge.svg?branch=master)](https://github.com/abhi1693/medusa-google-sheets-sync/actions/workflows/ci.yml)
[![Medusa 2.25.5](https://img.shields.io/badge/Medusa-2.25.5-7c3aed)](https://docs.medusajs.com/)
[![MIT license](https://img.shields.io/github/license/abhi1693/medusa-google-sheets-sync)](LICENSE)
[![Sponsor](https://img.shields.io/badge/Sponsor-abhi1693-ea4aaa?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/abhi1693)

Let staff update variant prices and stock counts from a private Google Sheet. Each row binds a SKU to its regular price in one currency and its total on-hand stock at one Medusa location.

| SKU | Price (USD) | Warehouse (Qty) |
| --- | ----------: | --------------: |
| CABLE-2M | 12.50 | 10 |
| ADAPTER-01 | 24.00 | 6 |

In **Settings → Google Sheets Sync**, **Store to Sheet** fills an empty tab and **Sheet to Store** imports pending edits. Both buttons work in either mode. In two-way mode, a price change, fulfillment, or restock in Medusa updates the sheet, and publishing a new SKU adds its row. In one-way mode, automatic updates run from the sheet to the store. An enrolled SKU stays editable when its product is unpublished.

![Google Sheets Sync settings in Medusa Admin with a Warehouse stock location, USD base prices and two-way sync enabled](docs/assets/sync-settings.png)

## Install

Version 0.1.0 targets Medusa **2.25.5**, Medusa UI **4.3.12**, React **19.3.1** and Node **22.22.0 or newer**. Minimum peers are Medusa 2.25.4, UI 4.3.11 and React 19.3.1. Keep 0.0.11 on older hosts. The integration uses the PostgreSQL-backed pricing and inventory modules. Configure the same plugin on the API and workers, with a shared Medusa locking provider across processes.

```sh
npm install @abhi1693/medusa-google-sheets-sync@0.1.0
```

Add the plugin to the existing `plugins` array in `medusa-config.ts`. Supply the application’s server-side staff authorization callback. The example uses an application-owned access policy.

```ts
import type { SyncOptions } from "@abhi1693/medusa-google-sheets-sync"

import { authorizeSheets } from "./src/config/access" // Your staff permission policy

const sheetsPlugin = {
  resolve: "@abhi1693/medusa-google-sheets-sync",
  options: {
    authorize: authorizeSheets,
  } satisfies SyncOptions,
}

// In your existing defineConfig call, include sheetsPlugin in plugins.
```

Run `npx medusa db:migrate`, rebuild Admin and start the API and worker. Set a stable `JWT_SECRET` of at least 32 characters before saving credentials in Admin. Staff configure the connection, location, currency and sync mode in Admin. Synchronization starts after the first manual catalog export.

## Connect Google and run the first sync

1. Enable the **Google Sheets API** and **Google Drive API** in the service account's Cloud project. Share a spreadsheet with the service account as **Editor** and choose an empty tab.
2. Open **Settings → Google Sheets Sync → Connection → Edit connection**. Paste the spreadsheet URL and the tab’s numeric `gid` (zero is valid). Upload the service-account JSON. Set a random webhook secret of at least 32 characters if using edit notifications. Click **Test connection**, then **Save**. Verification checks Drive trash status, the selected tab, and editor access.
3. Under **Sync settings**, choose the stock location, currency, sync direction and worksheet columns for SKU, price and quantity. The defaults are A, B and C. For a worksheet with serial number, SKU, description, price and quantity, use B, D and E. Click **Store to Sheet** once. This exports SKUs for published and unpublished products.
4. Enter a price or quantity as a number or numeric text. Thousands separators are supported, including Indian grouping (for example, `45,477` or `1,23,456.50`). **Sheet to Store** imports it immediately on demand. For automatic delivery on user edits, install the notifier below. A scheduled reconciliation runs every minute while automatic sync is enabled and also picks up edits made through the Sheets API.

### Set up edit notifications

Changing only the column mapping keeps the existing SKU enrollment. Choose each field from the headers in row 1 of the connected worksheet. Each dropdown shows its column letter and the actual header, including custom labels. Use **Refresh columns** after editing the layout. Save checks the selected headers again before accepting the mapping. An empty worksheet offers its existing blank columns for the first export. By default, existing SKU rows retain their order. Enable **Sort rows by SKU (A–Z)** in Sync settings to sort entire rows below the header after sync using the mapped SKU column. Notes and status cells move with their rows. Optionally map **Serial number column** to replace its values with consecutive numbers starting at 1 after sorting, or in existing row order when sorting is off. Blank SKU rows receive blank serial numbers. Leave it unmapped to keep existing values. Enable **Remove blank rows** to delete empty gaps and rows containing only a mapped serial number before sorting. Cleanup keeps notes, formulas, other values and unused trailing grid space. It defaults to off. Sync writes values to mapped columns and preserves column widths, formatting and other columns. The plugin uses the Sheets API row-one grid range for discovery and limits cell writes to the entered value. [Sheets data filters](https://developers.google.com/workspace/sheets/api/reference/rest/v4/spreadsheets/getByDataFilter) · [Sheets update requests](https://developers.google.com/workspace/sheets/api/reference/rest/v4/spreadsheets/request#UpdateCellsRequest)

Update the standalone Apps Script when upgrading an existing connection so edits beyond column C send immediate notifications. The scheduled check also picks up these edits.

Copy the [edit notifier](google/notify.gs) into a standalone Apps Script project owned by an operator with edit access to the sheet. Under **Project Settings → Script properties**, save these four values.

| Property | Value |
| --- | --- |
| `SPREADSHEET_ID` | The ID between `/d/` and `/edit` in the spreadsheet URL |
| `SHEET_ID` | The numeric tab ID from `gid=` |
| `NOTIFY_URL` | The public HTTPS backend URL ending in `/hooks/google-sheets-sync` |
| `WEBHOOK_SECRET` | The signing secret saved in Admin |

Run `installGoogleSheetsSync` once and authorize it. Give spreadsheet editors Viewer access to the standalone script project and reserve script editing for integration operators. The signed notification wakes the worker, which reads the configured workbook. Google does not fire the user-edit trigger for the plugin's own writes. [Google installable triggers](https://developers.google.com/apps-script/guides/triggers/installable)

### Google sign-in and sync status

A staff member with permission to manage the connection can use **Sign in with Google** in **Edit connection**. Configure a Google OAuth web client with the Sheets and Drive APIs enabled. Set `SHEETS_OAUTH_CLIENT_ID`, `SHEETS_OAUTH_CLIENT_SECRET` and `SHEETS_OAUTH_REDIRECT_URI` for the API and workers. Register the exact redirect URI for this installation’s Admin Google Sheets Sync page with Google. The Google account needs editor access to the chosen worksheet. The server verifies the workbook before replacing the old credential, and encrypts the offline refresh token with the same stable server key as the service-account credential. Removing the saved JSON or disconnecting Google stops access until staff reconnect. [Google web server authorization](https://developers.google.com/identity/protocols/oauth2/web-server)

In **Edit sync settings → Sync status column**, choose a column from the connected worksheet. A named column keeps its header. A blank column gets the header **Sync status** on the next sync. **Automatic** uses the existing **Sync status** header or adds one after the last occupied column. Successful imports show the result for price and quantity. Rejected edits show the affected field and the reason, including duplicate SKUs, invalid values and reservation conflicts. A later reconciliation updates the feedback after a correction. Blank input rows have an empty status. A full export labels matching rows as exported. Workbook-wide failures, including loss of Google access, appear in Admin Activity. Status is output only and does not participate in imports or export conflict detection.

## Incremental sync and workflow history

Sheet to Store, scheduled checks and change notifications compare the current sheet and catalog with the saved values. They still read the mapped columns to detect edits, reordered rows and duplicate SKUs. Only changed fields and eligible retries are submitted. A matching value is acknowledged without a write. In two-way mode, store changes patch individual cells and newly published products can append rows. The separate **Store to Sheet** action is a full catalog export.

One batch with pending changes creates one `google-sheets-sync-changes` execution, even when several SKUs change. An unchanged scheduled poll creates none. A processed Apps Script edit notification records its notification ID even when no fields need writing. Price writes, quantity writes, saving changes and reporting sheet status appear as separate steps. With the [Medusa Redis workflow engine](https://docs.medusajs.com/learn/fundamentals/workflows/store-executions), **Settings → Workflows** retains these runs for seven days. Input lists the SKU, target and changed values. Step output reports applied changes and failed writes. A completed batch can have individual failures. See **Activity** and the sheet for validation errors and row status. Start a new sync through the plugin, since direct workflow replay cannot authorize a write.

## Editing and recovery

- **Stock** is the physical total at the bound location. With 10 on hand and 3 reserved, the sheet shows 10. One unshared, single-unit inventory item and an existing level are required. The plugin rejects a count below current reservations.
- **Price** is the regular base price in the selected currency. Entering a valid positive price creates it when the enrolled variant has an existing price set and no base price in that currency. If someone deletes a price in Admin, its old sheet value is held until you enter a new price. The plugin respects that currency’s decimal precision. Blank cells skip incoming edits. Both fields can receive later native changes in two-way mode.
- **Conflicts** appear in **Activity**. If the same field changed on both sides, enter the current store value to accept it, then make a new edit. Deleted, reassigned, or duplicate SKUs and missing mappings are flagged there too.
- **Interrupted imports** are checked against the store on the next sync. **Sheet to Store** retries eligible failed writes at the current sheet values together with new edits. Automatic edit notifications leave held failures alone. Scheduled passes without fresh changes retry due transient failures. Temporary write failures are eligible for up to three retries after 1, 2 and 4 minutes on subsequent syncs. Successful fields are not repeated. Changed values, changed inventory versions, invalid mappings and reservation conflicts block unsafe retries. Unknown errors are held for review.
- **Stock mapping errors** distinguish disabled tracking, missing, shared or multiple items, unsupported unit counts, missing location levels, and links that change during a write. Each sync matches the sheet SKU to the Medusa **product variant SKU**, then follows its live inventory link to the configured location. The inventory item can have a different SKU. The plugin retains the count and timestamp for conflict detection and discards inventory IDs. With no previous count, a stable zero level can receive its first sheet count. For a different nonzero count, first enter the current Medusa count in the sheet to acknowledge it. The plugin never creates or relinks inventory records. Price edits remain independent.
- **Interrupted exports** can be retried with **Store to Sheet**. If the sheet changed in the meantime, **Activity → Abandon pending export** preserves the edited sheet and resolves the pending operation.

The [sync behavior guide](docs/sync-behavior.md) covers enrollment, concurrent edits, backups, and recovery after a timeout.

## Staff authorization

The `authorize(request, action)` callback receives an authenticated native staff request. Enforce permissions on the server and register the plugin routes in the host’s RBAC resource profile if it protects custom Admin endpoints.

| Action | Access to grant |
| --- | --- |
| `view` | Read sync status for products, prices, inventory and the bound location |
| `push` | Export the catalog or abandon its pending export |
| `pull` | Change both base prices and stock quantities |
| `settings.view` | Read settings and the list of stock locations |
| `settings.manage` | Read stock locations, test credentials and change settings |

When computing button availability for a route-scoped grant, evaluate the target POST operation. Keep credential material on the server. Uploaded keys and signing secrets are encrypted using the host's stable JWT secret.

## Development and releases

```sh
docker compose run --rm tools npm ci
docker compose run --rm tools sh -ec 'npm run format:check && npm run typecheck && npm run build && npm run check:package'
docker compose -f compose.yaml -f compose.ci.yaml --profile ci run --rm test
docker compose -f compose.yaml -f compose.ci.yaml --profile ci run --rm native
docker compose -f compose.yaml -f compose.ci.yaml --profile ci down
```

The native fixture installs the packed plugin, builds a Medusa application, applies migrations, and exercises pricing, inventory and recovery against disposable PostgreSQL with a simulated Google transport. See the [v0.1.0 release notes](docs/releases/0.1.0.md) and the [maintainer release procedure](docs/releasing.md).

## License

[MIT](LICENSE)

### Optional sync colors

Enable **Color cells by sync status** to apply conditional formatting to price, quantity and status separately. Green indicates success, red indicates failure and amber indicates pending, different or mixed results. Blank inputs are skipped. Disabling this option removes plugin rules from the connected tab on its next sync.
