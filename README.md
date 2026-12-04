# Medusa Google Sheets Sync

[![CI](https://github.com/abhi1693/medusa-google-sheets-sync/actions/workflows/ci.yml/badge.svg?branch=master)](https://github.com/abhi1693/medusa-google-sheets-sync/actions/workflows/ci.yml)
[![Medusa 2.22.4](https://img.shields.io/badge/Medusa-2.22.4-7c3aed)](https://docs.medusajs.com/)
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

Version 0.0.1 targets Medusa **2.22.4**, Medusa UI **4.2.11**, React **18.3.1** and Node **22.22.0 or newer**. The integration uses the PostgreSQL-backed pricing and inventory modules. Configure the same plugin on the API and workers, with a shared Medusa locking provider across processes.

```sh
npm install @abhi1693/medusa-google-sheets-sync@0.0.1
```

Add the plugin to the existing `plugins` array in `medusa-config.ts`. This example grants all five plugin operations to the native staff user IDs in a server-side environment variable. Applications with role-based access can supply their own callback.

```ts
import type { SyncOptions } from "@abhi1693/medusa-google-sheets-sync"

const sheetManagers = new Set(
  (process.env.GOOGLE_SHEETS_MANAGER_IDS ?? "")
    .split(",")
    .map((id) => id.trim())
    .filter(Boolean)
)

const sheetsPlugin = {
  resolve: "@abhi1693/medusa-google-sheets-sync",
  options: {
    spreadsheetId: "",
    sheetId: 0,
    locationId: "",
    currencyCode: "usd",
    twoWay: true,
    webhookSecret: "",
    authorize: async (req) =>
      req.auth_context?.actor_type === "user" &&
      sheetManagers.has(req.auth_context.actor_id),
  } satisfies SyncOptions,
}

// In your existing defineConfig call, include sheetsPlugin in plugins.
```

Run `npx medusa db:migrate`, rebuild Admin and start the API and worker. Set a stable `JWT_SECRET` of at least 32 characters before saving credentials in Admin. Deployment options supply initial defaults. Staff can save the connection, location, currency, and sync mode in Admin.

## Connect Google and run the first sync

1. Enable the **Google Sheets API** and **Google Drive API** in the service account's Cloud project. Share a spreadsheet with the service account as **Editor** and choose an empty tab.
2. Open **Settings → Google Sheets Sync → Connection → Edit connection**. Paste the spreadsheet URL and the tab’s numeric `gid` (zero is valid). Upload the service-account JSON or mount Application Default Credentials on both the API and worker. Set a random webhook secret of at least 32 characters if using edit notifications. Click **Test connection**, then **Save**. Verification checks Drive trash status, the selected tab, and editor access.
3. Under **Sync settings**, choose the stock location, currency, direction, and whether automatic sync should run. Click **Store to Sheet** once. This exports SKUs for published and unpublished products.
4. Edit a numeric price or quantity. **Sheet to Store** imports it immediately on demand. For automatic delivery on user edits, install the notifier below. A scheduled reconciliation runs every minute while automatic sync is enabled and also picks up edits made through the Sheets API.

### Set up edit notifications

Copy the [edit notifier](google/notify.gs) into a standalone Apps Script project owned by an operator with edit access to the sheet. Under **Project Settings → Script properties**, save these four values.

| Property | Value |
| --- | --- |
| `SPREADSHEET_ID` | The ID between `/d/` and `/edit` in the spreadsheet URL |
| `SHEET_ID` | The numeric tab ID from `gid=` |
| `NOTIFY_URL` | The public HTTPS backend URL ending in `/hooks/google-sheets-sync` |
| `WEBHOOK_SECRET` | The signing secret saved in Admin or supplied by the host |

Run `installGoogleSheetsSync` once and authorize it. Give spreadsheet editors Viewer access to the standalone script project and reserve script editing for integration operators. The signed notification wakes the worker, which reads the configured workbook. Google does not fire the user-edit trigger for the plugin's own writes. [Google installable triggers](https://developers.google.com/apps-script/guides/triggers/installable)

## Editing and recovery

- **Stock** is the physical total at the bound location. With 10 on hand and 3 reserved, the sheet shows 10. One unshared, single-unit inventory item and an existing level are required. The plugin rejects a count below current reservations.
- **Price** is an existing regular base price in the selected currency. The plugin respects that currency’s decimal precision. Blank cells skip incoming edits. Both fields can receive later native changes in two-way mode.
- **Conflicts** appear in **Activity**. If the same field changed on both sides, enter the current store value to accept it, then make a new edit. Deleted, reassigned, or duplicate SKUs and missing mappings are flagged there too.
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

The native fixture installs the packed plugin, builds a Medusa application, applies migrations, and exercises pricing, inventory and recovery against disposable PostgreSQL with a simulated Google transport. See the [v0.0.1 release notes](docs/releases/0.0.1.md) and the [maintainer release procedure](docs/releasing.md).

## License

[MIT](LICENSE)
