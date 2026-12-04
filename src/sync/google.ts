import { randomInt, randomUUID } from "node:crypto"
import { GoogleAuth } from "google-auth-library"
import { cellValue, type Cell } from "./grid"
import type {
  Backup,
  CatalogRow,
  ExportPlan,
  SheetPlan,
  ResolvedOptions,
} from "./types"

type GoogleTab = {
  properties: {
    sheetId: number
    title: string
    gridProperties: { rowCount: number; columnCount: number }
  }
  data?: { rowData?: { values?: Cell[] }[] }[]
}
const scopes = [
  "https://www.googleapis.com/auth/spreadsheets",
  "https://www.googleapis.com/auth/drive.metadata.readonly",
]
const defaultAuth = new GoogleAuth({ scopes })
export class WorkbookUnavailable extends Error {}

function sheetRow(row: (number | string | null)[]) {
  return {
    values: row.map((v) => ({
      userEnteredValue:
        typeof v === "string"
          ? { stringValue: v }
          : v === null
            ? undefined
            : { numberValue: v },
    })),
  }
}
export class Workbook {
  private auth: GoogleAuth
  constructor(
    private options: Pick<
      ResolvedOptions,
      "spreadsheetId" | "sheetId" | "headers"
    >,
    credentials?: { client_email: string; private_key: string }
  ) {
    this.auth = credentials
      ? new GoogleAuth({ credentials, scopes })
      : defaultAuth
  }
  async checkActive() {
    const { data } = await this.auth
      .request<{ trashed: boolean }>({
        url:
          "https://www.googleapis.com/drive/v3/files/" +
          encodeURIComponent(this.options.spreadsheetId),
        params: { fields: "trashed", supportsAllDrives: true },
        timeout: 15000,
        retry: false,
      })
      .catch((error) => {
        const status = error?.response?.status
        const oauth = error?.response?.data
        if (oauth?.error === "invalid_grant" || status === 401) {
          const missing =
            oauth?.error_description === "Invalid grant: account not found"
          throw new WorkbookUnavailable(
            missing
              ? "Google could not find the configured service account. Update its credentials in Connection."
              : "Google rejected the service account credentials. Check that the account and key are active."
          )
        }
        if (status === 404)
          throw new WorkbookUnavailable(
            "Google Drive could not find the workbook. Check its ID and sharing settings."
          )
        if (status === 403)
          throw new WorkbookUnavailable(
            "Google Drive denied access to the workbook metadata. Check the Drive API is enabled and the workbook is shared with the service account."
          )
        throw error
      })
    if (data.trashed === true)
      throw new WorkbookUnavailable(
        "This workbook is in Google Drive trash. Restore it or connect a different workbook."
      )
    if (data.trashed !== false)
      throw new WorkbookUnavailable(
        "Google Drive could not confirm that this workbook is active. Try again."
      )
  }
  async verifyAccess() {
    await this.checkActive()
    const { sheets } = (
      await this.auth.request<{
        sheets: { properties: { sheetId: number; title: string } }[]
      }>({
        url:
          "https://sheets.googleapis.com/v4/spreadsheets/" +
          encodeURIComponent(this.options.spreadsheetId),
        params: { fields: "sheets(properties(sheetId,title))" },
        timeout: 15000,
        retry: false,
      })
    ).data
    const tab = sheets.find(
      (s) => s.properties.sheetId === this.options.sheetId
    )
    if (!tab)
      throw new WorkbookUnavailable(
        "The selected tab could not be found in this workbook. Check the tab ID (gid)."
      )
    const marker = "sheets-sync-access-" + randomUUID()
    await this.post("batchUpdate", {
      requests: [
        {
          findReplace: {
            find: marker,
            replacement: marker,
            matchEntireCell: true,
            range: {
              sheetId: this.options.sheetId,
              startColumnIndex: 0,
              endColumnIndex: 1,
              startRowIndex: 0,
              endRowIndex: 1,
            },
          },
        },
      ],
    })
    return tab.properties.title
  }
  private async post<T>(method: string, body: unknown): Promise<T> {
    const id = encodeURIComponent(this.options.spreadsheetId)
    const response = await this.auth.request<T>({
      url: "https://sheets.googleapis.com/v4/spreadsheets/" + id + ":" + method,
      method: "POST",
      data: body,
      timeout: 20000,
      retry: false,
    })
    return response.data
  }
  async read(sheetId = this.options.sheetId) {
    const result = await this.post<{ sheets: GoogleTab[] }>(
      "getByDataFilter?fields=sheets(properties(sheetId,title,gridProperties),data(rowData(values(userEnteredValue,effectiveFormat(numberFormat(type))))))",
      {
        dataFilters: [
          { gridRange: { sheetId, startColumnIndex: 0, endColumnIndex: 3 } },
        ],
        includeGridData: true,
      }
    )
    const tab = result.sheets.find((tab) => tab.properties.sheetId === sheetId)
    if (!tab) throw Error("The configured Google Sheets tab could not be read.")
    const grid = (tab.data?.[0]?.rowData || []).map((row) =>
      [0, 1, 2].map((i) => cellValue(row.values?.[i]))
    )
    while (grid.length && grid[grid.length - 1].every((v) => v === null))
      grid.pop()
    return {
      grid,
      rows: tab.properties.gridProperties.rowCount,
      title: tab.properties.title,
    }
  }
  async hasBackup(id: number) {
    const response = await this.auth.request<{ sheets: GoogleTab[] }>({
      url:
        "https://sheets.googleapis.com/v4/spreadsheets/" +
        encodeURIComponent(this.options.spreadsheetId),
      params: { fields: "sheets(properties(sheetId))" },
      timeout: 20000,
    })
    return response.data.sheets.some((tab) => tab.properties.sheetId === id)
  }
  async cancelBatch(plan: Backup) {
    // Compete for the same unique sheet ID as the original atomic batch.
    // A delayed request can never overwrite edits after cancellation succeeds.
    const title = "Cancelled " + plan.backupTitle
    try {
      await this.post("batchUpdate", {
        requests: [
          {
            addSheet: {
              properties: {
                sheetId: plan.backupId,
                title,
                hidden: true,
                gridProperties: { rowCount: 1, columnCount: 3 },
              },
            },
          },
        ],
      })
      return true
    } catch (error) {
      if (!(await this.hasBackup(plan.backupId))) throw error
      const actual = (await this.read(plan.backupId)).title
      if (actual === title) return true
      if (actual === plan.backupTitle) return false
      throw new Error("The pending batch ID belongs to a different tab.")
    }
  }
  async export(plan: ExportPlan, gridRows: number) {
    const sheetId = this.options.sheetId
    const rows = [
      this.options.headers,
      ...plan.catalog.map((r: CatalogRow) => [r.sku, r.price, r.qty]),
    ].map(sheetRow)
    const requests: unknown[] = [this.copyTab(plan)]
    if (rows.length > gridRows)
      requests.push({
        appendDimension: {
          sheetId,
          dimension: "ROWS",
          length: rows.length - gridRows,
        },
      })
    requests.push({
      updateCells: {
        range: { sheetId, startColumnIndex: 0, endColumnIndex: 3 },
        rows,
        fields: "userEnteredValue",
      },
    })
    await this.post("batchUpdate", { requests })
  }
  private copyTab(plan: Backup) {
    return {
      duplicateSheet: {
        sourceSheetId: this.options.sheetId,
        newSheetId: plan.backupId,
        newSheetName: plan.backupTitle,
      },
    }
  }
  async writeChanges(plan: SheetPlan) {
    const requests: unknown[] = plan.patches.map(
      ({ rowIndex, field, after }) => ({
        updateCells: {
          start: {
            sheetId: this.options.sheetId,
            rowIndex,
            columnIndex: field === "price" ? 1 : 2,
          },
          rows: [{ values: [{ userEnteredValue: { numberValue: after } }] }],
          fields: "userEnteredValue",
        },
      })
    )
    if (plan.additions.length) {
      const previous =
        plan.gridRows === undefined || plan.appendAt === undefined
          ? await this.read()
          : null
      requests.push(
        ...this.publicationRequests(
          plan,
          plan.gridRows ?? previous!.rows,
          plan.appendAt ?? previous!.grid.length
        )
      )
    }
    await this.post("batchUpdate", {
      requests: [this.copyTab(plan), ...requests],
    })
  }
  private publicationRequests(
    plan: SheetPlan,
    gridRows: number,
    appendAt: number
  ): unknown[] {
    // Compute the anti-join against the actual pre-write snapshot inside the
    // same atomic batch. A collaborator can enter a new SKU after our read.
    // Only the scratch sheet is sorted or deduplicated.
    const sheetId = this.options.sheetId,
      scratch = randomInt(1, 2147483647)
    const n = plan.additions.length
    const keyColumn = {
      sheetId: scratch,
      startColumnIndex: 0,
      endColumnIndex: 1,
    }
    const prefix = randomUUID() + "-"
    return [
      {
        addSheet: {
          properties: {
            sheetId: scratch,
            hidden: true,
            gridProperties: {
              columnCount: 5,
              rowCount: Math.max(gridRows + n, n + 1),
            },
          },
        },
      },
      {
        copyPaste: {
          source: {
            sheetId: plan.backupId,
            startRowIndex: 0,
            startColumnIndex: 0,
            endColumnIndex: 1,
          },
          destination: { ...keyColumn, startRowIndex: 0, endRowIndex: 1 },
          pasteType: "PASTE_VALUES",
        },
      },
      {
        updateCells: {
          range: {
            sheetId: scratch,
            startRowIndex: 0,
            endRowIndex: 1,
            startColumnIndex: 0,
            endColumnIndex: 1,
          },
          fields: "userEnteredValue",
        },
      },
      ...plan.additions.map((r, i) => ({
        findReplace: {
          range: keyColumn,
          find: r.sku,
          replacement: prefix + i,
          matchEntireCell: true,
          matchCase: true,
          searchByRegex: false,
        },
      })),
      {
        appendCells: {
          sheetId: scratch,
          rows: plan.additions.map((r, i) =>
            sheetRow([prefix + i, 1, r.sku, r.price, r.qty])
          ),
          fields: "userEnteredValue",
        },
      },
      {
        deleteDuplicates: {
          range: { sheetId: scratch },
          comparisonColumns: [
            {
              sheetId: scratch,
              dimension: "COLUMNS",
              startIndex: 0,
              endIndex: 1,
            },
          ],
        },
      },
      {
        sortRange: {
          range: { sheetId: scratch },
          sortSpecs: [{ dimensionIndex: 1, sortOrder: "DESCENDING" }],
        },
      },
      // Insert whole rows so a concurrent human row or columns outside A:C
      // keep their contents. Suppressed candidates yield empty managed cells.
      ...(appendAt + n > gridRows
        ? [{ appendDimension: { sheetId, dimension: "ROWS", length: n } }]
        : []),
      {
        insertDimension: {
          range: {
            sheetId,
            dimension: "ROWS",
            startIndex: appendAt,
            endIndex: appendAt + n,
          },
          inheritFromBefore: true,
        },
      },
      {
        copyPaste: {
          source: {
            sheetId: scratch,
            startRowIndex: 0,
            endRowIndex: n,
            startColumnIndex: 2,
            endColumnIndex: 5,
          },
          destination: {
            sheetId,
            startRowIndex: appendAt,
            endRowIndex: appendAt + n,
            startColumnIndex: 0,
            endColumnIndex: 3,
          },
          pasteType: "PASTE_VALUES",
        },
      },
      { deleteSheet: { sheetId: scratch } },
    ]
  }
  async removeBackup(sheetId: number) {
    await this.post("batchUpdate", { requests: [{ deleteSheet: { sheetId } }] })
  }
}
