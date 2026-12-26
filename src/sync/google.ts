import { statusColorRequests } from "./status-colors"
import { statusHeader, type RowReport } from "./row-status"
import { checkHeaders } from "./grid"
import { googleScopes, oauthClient, type GoogleCredential } from "./oauth"
import { columnIndex, columnLetter, defaultColumns } from "./columns"
import { randomInt, randomUUID } from "node:crypto"
import { GoogleAuth, JWT } from "google-auth-library"
import { cellValue, type Cell } from "./grid"
import type { Backup, ExportPlan, SheetPlan, ResolvedOptions } from "./types"

type OutputCell = Cell & { note?: string; effectiveValue?: unknown }
type OutputRow = { values?: OutputCell[] }

function emptyRow(row: OutputRow, serialIndex?: number) {
  return !(row.values || []).some((cell, index) => {
    if (cell?.note) return true
    const value = cell?.userEnteredValue
    if (!value) return !!cell?.effectiveValue
    if (value.stringValue === "") return false
    if (
      index === serialIndex &&
      (value.numberValue !== undefined || /^\d+$/.test(value.stringValue ?? ""))
    )
      return false
    return true
  })
}
type GoogleTab = {
  conditionalFormats?: Parameters<typeof statusColorRequests>[4]
  properties: {
    sheetId: number
    title: string
    gridProperties: { rowCount: number; columnCount: number }
  }
  data?: { rowData?: OutputRow[] }[]
}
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
  private indexes: number[]
  private auth: GoogleAuth | ReturnType<typeof oauthClient>
  constructor(
    private options: Pick<
      ResolvedOptions,
      | "spreadsheetId"
      | "sheetId"
      | "headers"
      | "columns"
      | "serialColumn"
      | "statusColumn"
      | "removeBlankRows"
      | "colorSyncStatus"
      | "sortBySku"
    >,
    credentials: GoogleCredential
  ) {
    this.indexes = (options.columns ?? defaultColumns).map(columnIndex)
    if ("refreshToken" in credentials) {
      this.auth = oauthClient()
      this.auth.setCredentials({ refresh_token: credentials.refreshToken })
    } else {
      this.auth = new GoogleAuth({
        authClient: new JWT({
          email: credentials.client_email,
          key: credentials.private_key,
          scopes: googleScopes,
        }),
      })
    }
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
          if (!(this.auth instanceof GoogleAuth))
            throw new WorkbookUnavailable(
              "Google authorization expired or was revoked. Sign in again in Connection."
            )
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
  async listColumns() {
    const { sheetId } = this.options
    const { sheets } = await this.post<{ sheets: GoogleTab[] }>(
      "getByDataFilter?fields=sheets(properties(sheetId,gridProperties(columnCount)),data(rowData(values(userEnteredValue))))",
      {
        dataFilters: [
          { gridRange: { sheetId, startRowIndex: 0, endRowIndex: 1 } },
        ],
      }
    )
    const tab = sheets.find((s) => s.properties.sheetId === sheetId)
    if (!tab)
      throw new WorkbookUnavailable(
        "The connected worksheet could not be found."
      )
    const cells = tab.data?.[0]?.rowData?.[0]?.values ?? []
    const hasHeaders = cells.some(
      (cell) =>
        cell?.userEnteredValue &&
        cell.userEnteredValue.stringValue !== statusHeader
    )
    const statusColumns = Array.from(
      { length: tab.properties.gridProperties.columnCount },
      (_, index) => ({
        letter: columnLetter(index),
        header: cells[index]?.userEnteredValue?.stringValue ?? "",
      })
    )
    const columns = statusColumns.filter(
      (column) =>
        column.header !== statusHeader && (!hasHeaders || column.header.trim())
    )
    return { columns, statusColumns }
  }
  async read(sheetId = this.options.sheetId) {
    const result = await this.post<{ sheets: GoogleTab[] }>(
      "getByDataFilter?fields=sheets(properties(sheetId,title,gridProperties),data(rowData(values(userEnteredValue,effectiveFormat(numberFormat(type))))))",
      {
        dataFilters: [
          {
            gridRange: {
              sheetId,
              startColumnIndex: 0,
              endColumnIndex: Math.max(...this.indexes) + 1,
            },
          },
        ],
        includeGridData: true,
      }
    )
    const tab = result.sheets.find((tab) => tab.properties.sheetId === sheetId)
    if (!tab) throw Error("The configured Google Sheets tab could not be read.")
    const grid = (tab.data?.[0]?.rowData || []).map((row) =>
      this.indexes.map((i) => cellValue(row.values?.[i]))
    )
    while (grid.length && grid[grid.length - 1].every((v) => v === null))
      grid.pop()
    return {
      grid,
      rows: tab.properties.gridProperties.rowCount,
      title: tab.properties.title,
    }
  }
  private async outputTab(sheetId: number) {
    const { sheets } = await this.post<{ sheets: GoogleTab[] }>(
      "getByDataFilter?fields=sheets(properties(sheetId,title,gridProperties),conditionalFormats,data(rowData(values(userEnteredValue,note,effectiveValue,effectiveFormat(numberFormat(type))))))",
      { dataFilters: [{ gridRange: { sheetId } }] }
    )
    const tab = sheets.find((tab) => tab.properties.sheetId === sheetId)
    if (!tab)
      throw new WorkbookUnavailable(
        "The connected worksheet could not be found."
      )
    return tab
  }
  private async removeEmptyRows(rows: OutputRow[], serialIndex?: number) {
    // Ignore unused rows at the bottom of the grid. Process contiguous gaps
    // from the bottom so a deletion cannot shift the next target.
    let end = rows.length
    while (end > 1 && emptyRow(rows[end - 1])) end--
    const ranges: {
      sheetId: number
      dimension: "ROWS"
      startIndex: number
      endIndex: number
    }[] = []
    for (let i = end - 1; i >= 1; i--) {
      if (!emptyRow(rows[i], serialIndex)) continue
      const last = ranges.at(-1)
      if (last?.startIndex === i + 1) last.startIndex = i
      else
        ranges.push({
          sheetId: this.options.sheetId,
          dimension: "ROWS",
          startIndex: i,
          endIndex: i + 1,
        })
    }
    if (!ranges.length) return false
    const backup = {
      backupId: randomInt(1, 2147483647),
      backupTitle: "Row cleanup backup " + randomUUID(),
    }
    await this.post("batchUpdate", {
      requests: [
        this.copyTab(backup),
        ...ranges.map((range) => ({ deleteDimension: { range } })),
      ],
    })
    // The duplicate is the actual sheet immediately before deletion. Keep
    // it if an editor filled a gap between our read and the atomic batch.
    const snapshot = await this.outputTab(backup.backupId)
    const original = snapshot.data?.[0]?.rowData ?? []
    if (
      snapshot.properties.title !== backup.backupTitle ||
      ranges.some((r) =>
        original
          .slice(r.startIndex, r.endIndex)
          .some((row) => !emptyRow(row, serialIndex))
      )
    )
      throw new WorkbookUnavailable(
        "A row changed during cleanup. Review the preserved tab " +
          backup.backupTitle +
          "."
      )
    await this.removeBackup(backup.backupId)
    return true
  }
  async writeStatuses(
    reports: RowReport[],
    afterSort = false,
    cleaned = false
  ): Promise<void> {
    const sheetId = this.options.sheetId
    const tab = await this.outputTab(sheetId)
    const rows = tab.data?.[0]?.rowData || []
    const header = rows[0]?.values || []
    checkHeaders(
      this.indexes.map((i) => cellValue(header[i])),
      this.options.headers,
      this.options.columns
    )
    const matches = header.flatMap((cell, i) =>
      cell?.userEnteredValue?.stringValue === statusHeader ? [i] : []
    )
    const selected = this.options.statusColumn
    const selectedIndex = selected ? columnIndex(selected.letter) : undefined
    if (selected && selectedIndex !== undefined) {
      const cell = header[selectedIndex]?.userEnteredValue
      const empty =
        !cell &&
        !selected.header &&
        rows.every((row) => !row.values?.[selectedIndex]?.userEnteredValue)
      if (
        selectedIndex >= tab.properties.gridProperties.columnCount ||
        this.indexes.includes(selectedIndex) ||
        (!empty && cell?.stringValue !== (selected.header || statusHeader))
      )
        throw new WorkbookUnavailable(
          "The mapped Sync status column changed. Refresh the columns in Sync settings and select it again."
        )
    }
    if (!selected && (matches.length > 1 || this.indexes.includes(matches[0])))
      throw new WorkbookUnavailable(
        "Use one separate Sync status column, outside the SKU, price and quantity mapping."
      )
    // Append after all occupied cells, including merchant columns without a header.
    const outputIndex =
      selectedIndex ??
      matches[0] ??
      rows.reduce(
        (last, row) =>
          (row.values || []).reduce(
            (n, cell, i) => (cell?.userEnteredValue ? Math.max(n, i + 1) : n),
            last
          ),
        Math.max(...this.indexes) + 1
      )
    const serial = this.options.serialColumn
    const serialIndex = serial ? columnIndex(serial.letter) : undefined
    if (
      serial &&
      serialIndex !== undefined &&
      (!serial.header.trim() ||
        header[serialIndex]?.userEnteredValue?.stringValue !== serial.header ||
        this.indexes.includes(serialIndex) ||
        serialIndex === outputIndex)
    )
      throw new WorkbookUnavailable(
        "The mapped serial number column changed. Refresh the columns and select it again."
      )
    if (
      !cleaned &&
      !afterSort &&
      this.options.removeBlankRows &&
      (await this.removeEmptyRows(rows, serialIndex))
    )
      return this.writeStatuses(reports, false, true)
    const requests: unknown[] = []
    if (outputIndex >= tab.properties.gridProperties.columnCount)
      requests.push({
        appendDimension: {
          sheetId,
          dimension: "COLUMNS",
          length: outputIndex + 1 - tab.properties.gridProperties.columnCount,
        },
      })
    requests.push(
      ...statusColorRequests(
        sheetId,
        this.indexes,
        outputIndex,
        !!this.options.colorSyncStatus,
        tab.conditionalFormats
      )
    )
    const known = new Map(
      reports.map((report) => [JSON.stringify(report.values), report.message])
    )
    for (const [rowIndex, row] of rows.entries()) {
      const values = this.indexes.map((i) => cellValue(row.values?.[i]))
      const message =
        rowIndex === 0
          ? selected?.header || statusHeader
          : values.every((v) => v === null || v === "")
            ? ""
            : (known.get(JSON.stringify(values)) ?? "Pending sync")
      const current = row.values?.[outputIndex]?.userEnteredValue
      if (current?.stringValue === message || (!current && !message)) continue
      requests.push({
        updateCells: {
          start: { sheetId, rowIndex, columnIndex: outputIndex },
          rows: [sheetRow([message || null])],
          fields: "userEnteredValue",
        },
      })
    }
    // Sort last so every status uses the row positions just read. Omitting
    // column bounds keeps all merchant cells attached to the same SKU.
    let sorting = false
    if (!afterSort && this.options.sortBySku) {
      const dimensionIndex = this.indexes[0]
      const keys = rows
        .slice(1)
        .map(
          (row) =>
            row.values?.[dimensionIndex]?.userEnteredValue?.stringValue || ""
        )
      const order = new Intl.Collator("en", { sensitivity: "base" })
      if (
        keys.some(
          (key, i) =>
            i > 0 &&
            key &&
            (!keys[i - 1] || order.compare(keys[i - 1], key) > 0)
        )
      ) {
        sorting = true
        requests.push({
          sortRange: {
            range: { sheetId, startRowIndex: 1, endRowIndex: rows.length },
            sortSpecs: [{ dimensionIndex, sortOrder: "ASCENDING" }],
          },
        })
      }
    }
    if (serialIndex !== undefined && !sorting) {
      let count = 0
      for (let rowIndex = 1; rowIndex < rows.length; rowIndex++) {
        const values = rows[rowIndex].values
        const sku = values?.[this.indexes[0]]?.userEnteredValue
        const next =
          sku?.stringValue?.trim() || sku?.numberValue !== undefined
            ? ++count
            : null
        const current = values?.[serialIndex]?.userEnteredValue
        if (next === null ? !current : current?.numberValue === next) continue
        requests.push({
          updateCells: {
            start: { sheetId, rowIndex, columnIndex: serialIndex },
            rows: [sheetRow([next])],
            fields: "userEnteredValue",
          },
        })
      }
    }
    if (requests.length) await this.post("batchUpdate", { requests })
    // Google determines the final ordering, including blanks and ties.
    if (sorting && serialIndex !== undefined)
      await this.writeStatuses(reports, true)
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
                gridProperties: {
                  rowCount: 1,
                  columnCount: Math.max(...this.indexes) + 1,
                },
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
  async export(plan: ExportPlan, gridRows: number, grid: unknown[][]) {
    const sheetId = this.options.sheetId
    const remaining = new Map(plan.catalog.map((row) => [row.sku, row]))
    const rows: (string | number | null)[][] = [this.options.headers]
    // Keep the merchant's other cells on the same row as their SKU.
    for (const [sku] of grid.slice(1)) {
      const row = typeof sku === "string" ? remaining.get(sku) : undefined
      rows.push(row ? [row.sku, row.price, row.qty] : [null, null, null])
      if (row) remaining.delete(row.sku)
    }
    const requests: unknown[] = [this.copyTab(plan)]
    const appendAt = rows.length
    for (const row of remaining.values())
      rows.push([row.sku, row.price, row.qty])
    if (rows.length > gridRows)
      requests.push({
        appendDimension: {
          sheetId,
          dimension: "ROWS",
          length: rows.length - gridRows,
        },
      })
    if (grid.length && remaining.size)
      requests.push({
        insertDimension: {
          range: {
            sheetId,
            dimension: "ROWS",
            startIndex: appendAt,
            endIndex: rows.length,
          },
          inheritFromBefore: true,
        },
      })
    for (const [field, columnIndex] of this.indexes.entries())
      requests.push({
        updateCells: {
          start: { sheetId, rowIndex: 0, columnIndex },
          rows: rows.map((row) => sheetRow([row[field]])),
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
            columnIndex: this.indexes[field === "price" ? 1 : 2],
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
            startColumnIndex: this.indexes[0],
            endColumnIndex: this.indexes[0] + 1,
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
      ...this.indexes.map((column, i) => ({
        copyPaste: {
          source: {
            sheetId: scratch,
            startRowIndex: 0,
            endRowIndex: n,
            startColumnIndex: 2 + i,
            endColumnIndex: 3 + i,
          },
          destination: {
            sheetId,
            startRowIndex: appendAt,
            endRowIndex: appendAt + n,
            startColumnIndex: column,
            endColumnIndex: column + 1,
          },
          pasteType: "PASTE_VALUES",
        },
      })),
      { deleteSheet: { sheetId: scratch } },
    ]
  }
  async removeBackup(sheetId: number) {
    await this.post("batchUpdate", { requests: [{ deleteSheet: { sheetId } }] })
  }
}
