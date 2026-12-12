import { rowReports, type RowReport } from "./row-status"
import { randomInt, randomUUID } from "node:crypto"
import { canRetryWrite, interrupted, writeIssue } from "./retry"
import { Conflict, stockMappingProblem } from "./catalog"
import {
  digest,
  duplicateSkus,
  parseGrid,
  sheetNumber,
  validNumber,
} from "./grid"
import type { Workbook } from "./google"
import type {
  Intent,
  SyncChange,
  SyncResult,
  SyncSteps,
  CatalogRow,
  SyncRow,
  Field,
  Receipt,
  Issue,
  SheetRow,
  CellPatch,
  SheetPlan,
  ResolvedOptions,
  SyncState,
} from "./types"

export interface Operations {
  workbook: Pick<
    Workbook,
    | "read"
    | "hasBackup"
    | "export"
    | "writeChanges"
    | "removeBackup"
    | "cancelBatch"
  >
  batch?(changes: SyncChange[], steps: SyncSteps): Promise<void>
  notificationId?: string
  scheduled?: boolean
  manualPull?: boolean
  retryPrice?: { sku: string; value: number }
  report?(rows: RowReport[]): Promise<void>
  catalog(): Promise<CatalogRow[]>
  apply(
    before: SyncRow,
    current: CatalogRow,
    field: Field,
    value: number,
    since: string | null
  ): Promise<string | void>
  checkpoint(edit: Receipt): Promise<void>
  save(state: SyncState): Promise<void>
}
const fields: Field[] = ["price", "qty"]
const blank = (v: unknown) => v === null || v === ""
const pendingSheetEdits = (rows: SheetRow[], catalog: SyncRow[]) => {
  const map = new Map(catalog.map((r) => [r.sku, r]))
  return (
    duplicateSkus(rows).size > 0 ||
    rows.some((r) => {
      const prior = map.get(r.sku)
      return !prior || fields.some((f) => !blank(r[f]) && r[f] !== prior[f])
    })
  )
}

function newBackup() {
  return {
    backupId: randomInt(1, 2147483647),
    backupTitle: "Sync backup " + randomUUID(),
  }
}

async function removeBackup(
  state: SyncState,
  ops: Operations,
  plan: { backupId: number; backupTitle: string }
) {
  try {
    await ops.workbook.removeBackup(plan.backupId)
  } catch {
    state.lastError =
      "Sync completed. The temporary backup could not be removed: " +
      plan.backupTitle
    await ops.save(state)
  }
}

// Inventory links are valid only within a live Medusa lookup. Keep the
// count and version for detecting concurrent changes, never a write target.
function syncRow(row: SyncRow): SyncRow {
  const {
    sku,
    variantId,
    published,
    priceId,
    priceSetId,
    price,
    qty,
    stockVersion,
  } = row
  return {
    sku,
    variantId,
    published,
    priceId,
    priceSetId,
    price,
    qty,
    stockVersion,
  }
}

function acceptNativeField(before: SyncRow, native: SyncRow, field: Field) {
  before[field] = native[field]
  if (field === "price") {
    before.priceId = native.priceId
    before.priceSetId = native.priceSetId
  } else {
    before.stockVersion = native.stockVersion
  }
}

async function finishChanges(
  state: SyncState,
  ops: Operations,
  plan: SheetPlan
) {
  const copy = await ops.workbook.read(plan.backupId)
  if (copy.title === "Cancelled " + plan.backupTitle) {
    state.sheetPlan = null
    await ops.save(state)
    return
  }
  if (copy.title !== plan.backupTitle)
    throw new Conflict(
      "The sheet update backup is missing or was renamed. Restore its name to resume sync."
    )
  const baselines = new Map(state.baseline?.map((row) => [row.sku, row]))
  let raced = false
  for (const patch of plan.patches) {
    const source = copy.grid[patch.rowIndex] || []
    if (
      source[0] === patch.native.sku &&
      sheetNumber(source[patch.field === "price" ? 1 : 2]) === patch.before
    ) {
      const row = baselines.get(patch.native.sku)
      if (row) acceptNativeField(row, patch.native, patch.field)
    } else {
      // The copy is the actual preimage of this atomic batch. A sort or edit
      // may have displaced the cell. Hold the value we wrote until reviewed.
      raced = true
      if (typeof source[0] === "string") {
        state.displacedCells ??= []
        state.displacedCells.push({
          sku: source[0],
          field: patch.field,
          value: patch.after,
          backupTitle: plan.backupTitle,
        })
      }
    }
  }
  state.baseline!.push(
    ...plan.additions.filter((row) => !baselines.has(row.sku))
  )
  if (raced) state.backup = plan.backupTitle
  state.sheetPlan = null
  await ops.save(state)
  if (!raced) await removeBackup(state, ops, plan)
}

async function recoverChanges(
  state: SyncState,
  ops: Operations,
  config: ResolvedOptions
) {
  const plan = state.sheetPlan
  if (!plan) return
  // The unique duplicateSheet ID makes an uncertain batch safe to retry.
  if (!(await ops.workbook.hasBackup(plan.backupId))) {
    if (config.twoWay === false) {
      if (await ops.workbook.cancelBatch(plan)) {
        state.sheetPlan = null
        await ops.save(state)
        return
      }
    } else await ops.workbook.writeChanges(plan)
  }
  await finishChanges(state, ops, plan)
}

export async function finishExport(state: SyncState, ops: Operations) {
  const plan = state.exportPlan
  if (!plan) return
  // The backup and the data write belong to one atomic Sheets request.
  // A timed-out request may still complete on Google. Keep the intent until
  // its outcome is known; a retry uses the same unique backup ID.
  const copy = await ops.workbook.read(plan.backupId)
  if (copy.title === "Cancelled " + plan.backupTitle) {
    state.exportPlan = null
    state.lastError = null
    await ops.save(state)
    return
  }
  if (copy.title !== plan.backupTitle)
    throw new Conflict(
      "The expected backup tab is missing or was renamed. Review the interrupted export."
    )
  const raced = plan.preserveBackup || digest(copy.grid) !== plan.before
  state.baseline = plan.catalog
  state.lastPush = state.lastRead = new Date().toISOString()
  state.intent = null
  state.issues = []
  state.exportPlan = null
  if (raced) state.backup = plan.backupTitle
  state.lastError = null
  await ops.save(state)
  if (!raced) await removeBackup(state, ops, plan)
}

export async function abandonExport(
  state: SyncState,
  ops: Operations,
  expected: string
) {
  const plan = state.exportPlan
  if (!plan || plan.backupTitle !== expected)
    throw new Conflict("The pending export changed. Refresh sync activity.")
  if (await ops.workbook.cancelBatch(plan)) {
    state.exportPlan = null
    state.lastError = null
    await ops.save(state)
  } else await finishExport(state, ops)
}

export async function push(
  state: SyncState,
  config: ResolvedOptions,
  ops: Operations
) {
  await recoverChanges(state, ops, { ...config, twoWay: true })
  if (state.exportPlan) {
    const plan = state.exportPlan
    if (!(await ops.workbook.hasBackup(plan.backupId))) {
      const source = await ops.workbook.read()
      if (digest(source.grid) !== plan.before)
        throw new Conflict(
          "Sheet changed during the interrupted export. Inspect the pending export before retrying."
        )
      await ops.workbook.export(plan, source.rows, source.grid)
    }
    return finishExport(state, ops)
  }
  if (state.displacedCells?.length)
    throw new Conflict(
      "Review the cells preserved in the backup tab before pushing."
    )
  if (state.intent)
    throw new Conflict(
      "A store write is being reconciled. Wait for the next sheet read."
    )
  const source = await ops.workbook.read()
  const rows = parseGrid(source.grid, config.headers, config.columns)
  const catalog = await ops.catalog()
  const variantIds = new Map(catalog.map((r) => [r.sku, r.variantId]))
  const retired = new Set(
    state.baseline
      ?.filter((r) => variantIds.get(r.sku) !== r.variantId)
      .map((r) => r.sku)
  )
  const liveRows = rows.filter((r) => !retired.has(r.sku))
  if (
    liveRows.length &&
    (!state.baseline || pendingSheetEdits(liveRows, state.baseline))
  )
    throw new Conflict(
      "Sheet contains unimported values. Review the edits before pushing. For the first push use an empty tab."
    )
  const plan = {
    ...newBackup(),
    catalog: catalog.map(syncRow),
    preserveBackup: pendingSheetEdits(
      rows.filter((r) => retired.has(r.sku)),
      state.baseline || []
    ),
    before: digest(source.grid),
  }
  state.exportPlan = plan
  await ops.save(state)
  await ops.workbook.export(plan, source.rows, source.grid)
  await finishExport(state, ops)
}

export async function pull(
  state: SyncState,
  config: ResolvedOptions,
  ops: Operations
) {
  await recoverChanges(state, ops, config)
  if (state.exportPlan) {
    if (await ops.workbook.hasBackup(state.exportPlan.backupId))
      await finishExport(state, ops)
    else
      throw new Conflict(
        "The previous export is incomplete. Retry Store to Sheet."
      )
  }
  if (!state.baseline) return
  const started = new Date().toISOString()
  const source = await ops.workbook.read()
  const rows = parseGrid(source.grid, config.headers, config.columns)
  if (!source.grid.length) throw new Conflict("The sheet header is missing.")
  state.baseline = state.baseline.map(syncRow)
  const baselines = new Map(state.baseline.map((r) => [r.sku, r]))
  const duplicates = duplicateSkus(rows)
  const issues: Issue[] = []
  const previous = state.issues
  const current = new Map((await ops.catalog()).map((r) => [r.sku, r]))
  if (state.intent) {
    const { sku, field, value, creatingPrice } = state.intent
    const row = baselines.get(sku)
    const native = current.get(sku)
    if (
      row &&
      native?.[field] === value &&
      row.variantId === native.variantId &&
      (field === "qty"
        ? !stockMappingProblem(native)
        : creatingPrice
          ? !!native.priceId &&
            !!row.priceSetId &&
            row.priceSetId === native.priceSetId
          : row.priceId === native.priceId)
    )
      acceptNativeField(row, native, field)
    else {
      const i = previous.findIndex(
        (issue) => issue.sku === sku && issue.field === field
      )
      if (i >= 0) previous.splice(i, 1)
      previous.push(interrupted(state.intent))
    }
    state.intent = null
    await ops.save(state)
  }
  const pending: { edit: Intent; before: SyncRow; native: CatalogRow }[] = []
  const patches: CellPatch[] = []
  const rowIndices = new Map(
    source.grid.slice(1).map((r, index) => [r[0], index + 1])
  )
  if (config.twoWay !== false) {
    const previousCount = baselines.size
    for (const row of rows) {
      const published = current.get(row.sku)
      if (
        published?.published &&
        !baselines.has(row.sku) &&
        !duplicates.has(row.sku)
      ) {
        const enrolled = syncRow(published)
        baselines.set(row.sku, enrolled)
        state.baseline.push(enrolled)
      }
    }
    if (baselines.size !== previousCount) await ops.save(state)
  }
  const additions =
    config.twoWay === false
      ? []
      : Array.from(current.values())
          .filter(
            (r) =>
              r.published && !baselines.has(r.sku) && !rowIndices.has(r.sku)
          )
          .map(syncRow)
  const displaced = state.displacedCells || []
  state.displacedCells = displaced.filter((entry) =>
    rows.some((r) => r.sku === entry.sku && r[entry.field] === entry.value)
  )
  for (const row of rows) {
    const before = baselines.get(row.sku)
    if (!before || duplicates.has(row.sku)) {
      issues.push({
        sku: row.sku,
        message: duplicates.has(row.sku)
          ? "Duplicate SKU."
          : "Unknown or missing SKU.",
      })
      continue
    }
    const native = current.get(row.sku)
    if (!native || native.variantId !== before.variantId) {
      issues.push({
        sku: row.sku,
        message:
          "SKU removed or reassigned in the store. Use Store to Sheet to refresh this row.",
      })
      continue
    }
    for (const field of fields) {
      const value = row[field]
      const prior = before[field]
      const store = native[field]
      const displacedCell = state.displacedCells.find(
        (entry) =>
          entry.sku === row.sku &&
          entry.field === field &&
          entry.value === value
      )
      if (displacedCell) {
        issues.push({
          sku: row.sku,
          field,
          message:
            "This cell changed during sync. Review its previous value in " +
            displacedCell.backupTitle +
            " and enter the intended value, or clear the cell before pushing.",
        })
        continue
      }
      if (field === "qty") {
        const problem = stockMappingProblem(native)
        if (problem) {
          if (!blank(value) || prior !== null)
            issues.push({ sku: row.sku, field, message: problem })
          continue
        }
      }
      // An unchanged sheet value must not undo a deliberate price deletion.
      const createPrice =
        field === "price" &&
        store === null &&
        !!native.priceSetId &&
        native.priceSetId === before.priceSetId &&
        value !== prior &&
        validNumber("price", value, config.currencyDigits)
      if (store === null && prior !== null && !createPrice) {
        issues.push({
          sku: row.sku,
          field,
          message:
            field === "price"
              ? "The base price mapping is missing. Restore it or refresh the sheet."
              : "The inventory mapping at this location is missing. Restore it or refresh the sheet.",
        })
        continue
      }
      if (value === prior || blank(value)) {
        if (value === prior && prior === store)
          acceptNativeField(before, native, field)
        if (
          config.twoWay !== false &&
          (validNumber(field, store, config.currencyDigits) ||
            (field === "price" && store === 0))
        ) {
          if (store !== prior)
            patches.push({
              native: syncRow(native),
              field,
              rowIndex: rowIndices.get(row.sku)!,
              before: blank(value) ? null : prior,
              after: store,
            })
          else acceptNativeField(before, native, field)
        }
        continue
      }
      if (
        !validNumber(field, value, config.currencyDigits) &&
        !(field === "price" && value === 0 && store === 0)
      ) {
        issues.push({
          sku: row.sku,
          field,
          message: "Enter a valid numeric value.",
        })
        continue
      }
      const held = previous.find(
        (i) => i.sku === row.sku && i.field === field && i.value === value
      )
      if (store === value) {
        acceptNativeField(before, native, field)
        continue
      }
      const selected =
        ops.retryPrice?.sku === row.sku &&
        field === "price" &&
        ops.retryPrice.value === value
      if (
        held &&
        !selected &&
        !(ops.manualPull && canRetryWrite(held)) &&
        (!ops.scheduled ||
          held.retryAt === undefined ||
          held.retryAt > Date.now())
      ) {
        issues.push(held)
        continue
      }
      if (held && field === "price" && createPrice && prior !== null) {
        issues.push({
          sku: row.sku,
          field,
          value,
          message:
            "The store price was removed after the failed write. Review it before entering a new value.",
        })
        continue
      }
      if (
        held &&
        field === "qty" &&
        before.stockVersion &&
        before.stockVersion !== native.stockVersion
      ) {
        issues.push({
          sku: row.sku,
          field,
          value,
          message:
            "Inventory changed since the interrupted write. Review the current count.",
        })
        continue
      }
      // A newly linked empty level can receive its first count. Keep the
      // last-read cutoff so a recent sale to zero cannot be overwritten.
      const initialCount = field === "qty" && prior === null && store === 0
      if (store !== prior && store !== value && !createPrice && !initialCount) {
        issues.push({
          sku: row.sku,
          field,
          message:
            "Sheet has " +
            value +
            ", store has " +
            (store ?? "no mapped value") +
            ". Enter the current store value to accept it. You can then submit a new edit.",
        })
        continue
      }
      const edit: Intent = {
        sku: row.sku,
        field,
        value,
        attempts: held ? (held.attempts ?? 1) + 1 : 1,
        observedSince:
          held?.observedSince === undefined
            ? state.lastRead
            : held.observedSince,
        ...(createPrice ? { creatingPrice: true } : {}),
      }
      pending.push({ edit, before, native })
    }
  }
  if (ops.retryPrice) {
    if (
      pending.length !== 1 ||
      pending[0].edit.sku !== ops.retryPrice.sku ||
      pending[0].edit.field !== "price" ||
      pending[0].edit.value !== ops.retryPrice.value ||
      patches.length ||
      additions.length
    )
      throw new Conflict(
        "The selected price is no longer the only pending edit."
      )
  }
  // A scheduled retry must never piggyback on a new edit.
  if (
    !ops.manualPull &&
    (pending.some(({ edit }) => edit.attempts === 1) ||
      patches.length ||
      additions.length)
  ) {
    for (let i = pending.length - 1; i >= 0; i--) {
      const { edit } = pending[i]
      if (edit.attempts === 1) continue
      const prior = previous.find(
        (issue) =>
          issue.sku === edit.sku &&
          issue.field === edit.field &&
          issue.value === edit.value
      )
      if (prior) {
        issues.push(prior)
        pending.splice(i, 1)
      }
    }
  }
  const changes: SyncChange[] = [
    ...pending.map(({ edit: { sku, field, value } }) => ({
      sku,
      field,
      value,
      target: "store" as const,
    })),
    ...patches.map(({ native, field, after }) => ({
      sku: native.sku,
      field,
      value: after,
      target: "sheet" as const,
    })),
    ...additions.map(({ sku }) => ({ sku, target: "append" as const })),
  ]
  const applyField = async (target: Field): Promise<SyncResult> => {
    let applied = 0
    const failed: SyncResult["failed"] = []
    for (const { edit, before, native } of pending) {
      if (edit.field !== target) continue
      const { sku, field, value } = edit
      state.intent = edit
      await ops.checkpoint(edit)
      let receipt: Receipt
      try {
        const version = await ops.apply(
          field === "qty" && before.qty === null && native.qty === 0
            ? { ...before, qty: 0 }
            : before,
          native,
          field,
          value,
          edit.observedSince ?? null
        )
        if (field === "qty" && version) native.stockVersion = version
        const time = new Date().toISOString()
        receipt = {
          ...edit,
          applied: true,
          ...(field === "price" ? { priceId: native.priceId } : {}),
          time,
          before: native[field],
          stockVersion: version || undefined,
        }
      } catch (error) {
        const issue = writeIssue(edit, error)
        issues.push(issue)
        failed.push({ sku, field, message: issue.message })
        receipt = { ...edit, issue }
      }
      await ops.checkpoint(receipt)
      if (receipt.applied && receipt.time) {
        applied++
        state.recent = [
          {
            sku,
            field,
            before: native[field],
            after: value,
            time: receipt.time,
          },
          ...state.recent,
        ].slice(0, 100)
        native[field] = value
        acceptNativeField(before, native, field)
      }
      state.intent = null
    }
    return { applied, failed }
  }
  const saveChanges = async () => {
    state.issues = issues
    state.lastRead = started
    state.lastError = null
    if (patches.length || additions.length) {
      const plan = {
        ...newBackup(),
        patches,
        additions,
        appendAt: source.grid.length,
        gridRows: source.rows,
      }
      state.sheetPlan = plan
      await ops.save(state)
      await ops.workbook.writeChanges(plan)
      await finishChanges(state, ops, plan)
    } else {
      await ops.save(state)
    }
    return { patched: patches.length, added: additions.length }
  }
  const report = async () => {
    if (ops.report) {
      const checked = source.grid.map((row) => [...row])
      for (const patch of patches)
        checked[patch.rowIndex][patch.field === "price" ? 1 : 2] = patch.after
      for (const row of additions) checked.push([row.sku, row.price, row.qty])
      await ops.report(
        rowReports(checked, current, [
          ...issues,
          ...(state.displacedCells ?? []).map((cell) => ({
            sku: cell.sku,
            field: cell.field,
            message: "Review the concurrent edit in " + cell.backupTitle + ".",
          })),
        ])
      )
    }
    return { issues: issues.length }
  }
  const steps = {
    prices: () => applyField("price"),
    quantities: () => applyField("qty"),
    saveChanges,
    report,
  }
  if ((changes.length || ops.notificationId) && ops.batch)
    await ops.batch(changes, steps)
  else {
    await steps.prices()
    await steps.quantities()
    await steps.saveChanges()
    await steps.report()
  }
}
