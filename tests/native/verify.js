const assert = require("node:assert/strict")
const path = require("node:path")
const { GoogleAuth } = require("google-auth-library")
const { Modules } = require("@medusajs/framework/utils")
const { createProductsWorkflow } = require("@medusajs/medusa/core-flows")
const root = path.dirname(
  require.resolve("@abhi1693/medusa-google-sheets-sync/package.json")
)
const { synchronize, status } = require(
  path.join(root, ".medusa/server/src/sync/service")
)
const { applyValue, catalog } = require(
  path.join(root, ".medusa/server/src/sync/catalog")
)

exports.default = async function verify({ container }) {
  const service = container.resolve("googleSheetsSync")
  const sheets = new Map([[0, []]])
  const titles = new Map([[0, "Sheet"]])
  let trashed = false
  let sheetsRequests = 0
  let beforeBatch = () => {}
  GoogleAuth.prototype.request = async function (req) {
    if (req.url === "https://www.googleapis.com/drive/v3/files/workbook") {
      assert.deepEqual(req.params, {
        fields: "trashed",
        supportsAllDrives: true,
      })
      return { data: { trashed } }
    }
    sheetsRequests++
    if (req.url.includes(":getByDataFilter")) {
      const tab = req.data.dataFilters[0].gridRange.sheetId
      return {
        data: {
          sheets: [
            {
              properties: {
                sheetId: tab,
                title: titles.get(tab),
                gridProperties: { rowCount: 100, columnCount: 26 },
              },
              data: [{ rowData: sheets.get(tab) }],
            },
          ],
        },
      }
    }
    if (req.url.endsWith(":batchUpdate")) {
      beforeBatch(req.data.requests)
      for (const r of req.data.requests) {
        assert.ok(!r.autoResizeDimensions && !r.updateDimensionProperties)
        if (r.updateCells)
          assert.equal(r.updateCells.fields, "userEnteredValue")
        if (r.addSheet) {
          const props = r.addSheet.properties
          if (sheets.has(props.sheetId)) throw Error("Sheet ID already exists")
          sheets.set(props.sheetId, [])
          titles.set(props.sheetId, props.title)
        }
        if (r.copyPaste) {
          const { source: a, destination: b } = r.copyPaste
          const source = sheets.get(a.sheetId)
          const count =
            (a.endRowIndex ?? source.length) - (a.startRowIndex ?? 0)
          const dest = sheets.get(b.sheetId)
          for (let i = 0; i < count; i++) {
            const values =
              source[(a.startRowIndex ?? 0) + i]?.values.slice(
                a.startColumnIndex,
                a.endColumnIndex
              ) || []
            const row = (dest[(b.startRowIndex ?? 0) + i] ??= { values: [] })
            for (
              let col = 0;
              col < a.endColumnIndex - a.startColumnIndex;
              col++
            )
              row.values[b.startColumnIndex + col] = structuredClone(
                values[col]
              )
          }
        }
        if (r.findReplace && r.findReplace.matchCase) {
          const { range, find, replacement } = r.findReplace
          for (const row of sheets.get(range.sheetId))
            if (row.values[0]?.userEnteredValue?.stringValue === find)
              row.values[0].userEnteredValue.stringValue = replacement
        }
        if (r.deleteDuplicates) {
          const id = r.deleteDuplicates.range.sheetId,
            seen = new Set()
          sheets.set(
            id,
            sheets.get(id).filter((row) => {
              const key =
                row.values[0]?.userEnteredValue?.stringValue?.toLowerCase()
              if (seen.has(key)) return false
              seen.add(key)
              return true
            })
          )
        }
        if (r.sortRange?.range.sheetId === 0) {
          const { range, sortSpecs } = r.sortRange
          assert.deepEqual(range, {
            sheetId: 0,
            startRowIndex: 1,
            endRowIndex: sheets.get(0).length,
          })
          assert.deepEqual(sortSpecs, [
            { dimensionIndex: 1, sortOrder: "ASCENDING" },
          ])
          const tab = sheets.get(0)
          tab.splice(
            1,
            tab.length - 1,
            ...tab
              .slice(1)
              .sort((a, b) =>
                a.values[1].userEnteredValue.stringValue.localeCompare(
                  b.values[1].userEnteredValue.stringValue
                )
              )
          )
        } else if (r.sortRange)
          sheets
            .get(r.sortRange.range.sheetId)
            .sort(
              (a, b) =>
                (b.values[1]?.userEnteredValue?.numberValue ?? 0) -
                (a.values[1]?.userEnteredValue?.numberValue ?? 0)
            )
        if (r.deleteDimension) {
          const { sheetId, dimension, startIndex, endIndex } =
            r.deleteDimension.range
          assert.equal(dimension, "ROWS")
          assert.ok(startIndex >= 1)
          sheets.get(sheetId).splice(startIndex, endIndex - startIndex)
        }
        if (r.insertDimension) {
          const { sheetId, startIndex, endIndex } = r.insertDimension.range
          sheets.get(sheetId).splice(
            startIndex,
            0,
            ...Array.from({ length: endIndex - startIndex }, () => ({
              values: [],
            }))
          )
        }
        if (r.duplicateSheet && sheets.has(r.duplicateSheet.newSheetId))
          throw Error("Sheet ID already exists")
        if (r.duplicateSheet)
          titles.set(r.duplicateSheet.newSheetId, r.duplicateSheet.newSheetName)
        if (r.duplicateSheet)
          sheets.set(
            r.duplicateSheet.newSheetId,
            structuredClone(sheets.get(0))
          )
        if (r.updateCells?.start) {
          const { sheetId, rowIndex, columnIndex } = r.updateCells.start
          for (const [offset, update] of r.updateCells.rows.entries()) {
            const row = (sheets.get(sheetId)[rowIndex + offset] ??= {
              values: [],
            })
            for (const [col, cell] of update.values.entries())
              row.values[columnIndex + col] = structuredClone(cell)
          }
        } else if (r.updateCells) {
          const id = r.updateCells.range.sheetId
          if (r.updateCells.rows)
            sheets.set(id, structuredClone(r.updateCells.rows))
          else
            sheets.get(id)[r.updateCells.range.startRowIndex] = { values: [] }
        }
        if (r.appendCells)
          sheets
            .get(r.appendCells.sheetId)
            .push(...structuredClone(r.appendCells.rows))
        if (r.deleteSheet) sheets.delete(r.deleteSheet.sheetId)
      }
      return { data: {} }
    }
    if (req.params?.fields === "sheets(properties(sheetId,title))")
      return {
        data: { sheets: [{ properties: { sheetId: 0, title: "Sheet" } }] },
      }
    if (req.params?.fields === "sheets(properties(sheetId))")
      return {
        data: {
          sheets: [...sheets.keys()].map((sheetId) => ({
            properties: { sheetId },
          })),
        },
      }
    throw Error("Unexpected Google request.")
  }
  const currencies = container.resolve(Modules.CURRENCY)
  if (!(await currencies.listCurrencies({ code: ["inr"] })).length)
    await currencies.createCurrencies({
      code: "inr",
      symbol: "₹",
      symbol_native: "₹",
      name: "Indian rupee",
      decimal_digits: 2,
      rounding: 0,
    })
  const stock = container.resolve(Modules.STOCK_LOCATION)
  const warehouse = await stock.createStockLocations({
    id: "sloc_sheet_warehouse",
    name: "Warehouse",
  })
  const second = await stock.createStockLocations({ name: "Other" })
  const { readSettings, changeSettings, runtime, locked } = require(
    path.join(root, ".medusa/server/src/sync/settings")
  )
  const initial = await readSettings(container)
  assert.equal(initial.revision, 0)
  assert.equal(initial.locations.length, 2)
  const crypto = require("node:crypto")
  process.env.JWT_SECRET = crypto.randomBytes(32).toString("hex")
  const privateKey = crypto
    .generateKeyPairSync("rsa", { modulusLength: 2048 })
    .privateKey.export({ type: "pkcs8", format: "pem" })
  const json = JSON.stringify({
    type: "service_account",
    client_email: "fixture@example.test",
    private_key: privateKey,
  })
  const secret = crypto.randomBytes(32).toString("hex")
  const connection = {
    revision: 0,
    section: "connection",
    spreadsheetId: "workbook",
    sheetId: 0,
    serviceAccountJson: json,
    webhookSecret: secret,
  }
  assert.equal(initial.spreadsheetId, "")
  assert.equal(initial.locationId, "")
  assert.equal(initial.serviceAccountEmail, null)
  assert.equal((await status(container)).configured, false)
  await synchronize(container, "reconcile")
  await assert.rejects(synchronize(container, "push"), /service-account key/)
  for (const verifyOnly of [true, false])
    await assert.rejects(
      changeSettings(
        container,
        { ...connection, serviceAccountJson: "" },
        verifyOnly
      ),
      /Upload a Google service-account JSON key/
    )
  assert.equal(sheetsRequests, 0)
  await changeSettings(container, connection)
  await changeSettings(container, {
    section: "sync",
    revision: 1,
    locationId: warehouse.id,
    currencyCode: "inr",
    twoWay: true,
    automatic: true,
  })
  const { id: initialId, config: options } = await runtime(container)
  assert.equal((await status(container)).configured, true)
  const inventory = container.resolve(Modules.INVENTORY)
  const item = await inventory.createInventoryItems({ sku: "sheet-item" })
  const profile = await container
    .resolve(Modules.FULFILLMENT)
    .createShippingProfiles({ name: "fixture", type: "default" })
  const {
    result: [product],
  } = await createProductsWorkflow(container).run({
    input: {
      products: [
        {
          title: "Sheets native fixture",
          status: "draft",
          shipping_profile_id: profile.id,
          options: [{ title: "Size", values: ["One"] }],
          variants: [
            {
              sku: "001",
              title: "One",
              options: { Size: "One" },
              manage_inventory: true,
              inventory_items: [
                { inventory_item_id: item.id, required_quantity: 1 },
              ],
              prices: [
                { currency_code: "inr", amount: 100 },
                { currency_code: "usd", amount: 20 },
              ],
            },
          ],
        },
      ],
    },
  })
  const pair = { inventory_item_id: item.id, location_id: warehouse.id }
  await inventory.createInventoryLevels([
    { ...pair, stocked_quantity: 0 },
    { ...pair, location_id: second.id, stocked_quantity: 7 },
  ])
  const { listWorksheetColumns } = require(
    path.join(root, ".medusa/server/src/sync/settings")
  )
  const blankOptions = await listWorksheetColumns(container)
  assert.equal(blankOptions.columns.length, 26)
  assert.deepEqual(blankOptions.columns[25], { letter: "Z", header: "" })
  await synchronize(container, "push")
  assert.equal((await status(container)).rows, 1)
  assert.equal(
    sheets.get(0)[0].values[2].userEnteredValue.stringValue,
    "Warehouse (Qty)"
  )
  const row = () => sheets.get(0)[1].values
  assert.deepEqual(
    row()
      .slice(0, 3)
      .map((cell) => cell.userEnteredValue),
    [{ stringValue: "001" }, { numberValue: 100 }, { numberValue: 0 }]
  )
  const {
    createStep,
    createWorkflow,
    StepResponse,
    WorkflowResponse,
  } = require("@medusajs/framework/workflows-sdk")
  const job = require(
    path.join(root, ".medusa/server/src/jobs/reconcile-google-sheet")
  ).default
  const scheduledStep = createStep(
    "test-sheets-scheduled-step",
    async (_input, { container: scope }) => {
      await job(scope)
      return new StepResponse(true)
    }
  )
  const scheduled = createWorkflow(
    "test-sheets-scheduled-job",
    function (input) {
      return new WorkflowResponse(scheduledStep(input))
    }
  )
  const runScheduled = () => scheduled(container).run({ input: {} })
  const executions = () =>
    container
      .resolve(Modules.WORKFLOW_ENGINE)
      .listWorkflowExecutions(
        { workflow_id: "google-sheets-sync-changes" },
        { take: null }
      )
  const initialRuns = (await executions()).length
  // Simulate an older checkpoint with stale inventory IDs. The first edit
  // must lock the item selected by the live SKU lookup.
  const [withoutLinks] = await service.listSheetSyncStates({})
  Object.assign(
    withoutLinks.data.baseline.find((r) => r.sku === "001"),
    {
      itemId: "obsolete-item",
      levelId: "obsolete-level",
      qty: null,
      stockVersion: undefined,
    }
  )
  await service.updateSheetSyncStates({
    id: withoutLinks.id,
    data: withoutLinks.data,
  })
  // Run consecutive manual imports with no intervening reconciliation.
  for (const value of [100, 12, 10]) {
    row()[2] = { userEnteredValue: { numberValue: value } }
    await synchronize(container, "pull")
    const observed = (await catalog(container, options))[0]
    const [checkpoint] = await service.listSheetSyncStates({})
    const saved = checkpoint.data.baseline.find((r) => r.sku === "001")
    assert.equal(observed.sku, "001")
    assert.equal(observed.itemId, item.id)
    assert.equal("itemId" in saved, false)
    assert.equal("levelId" in saved, false)
    assert.equal(
      observed.qty,
      value,
      JSON.stringify({
        value,
        observed,
        checkpoint: checkpoint.data.baseline,
        issues: checkpoint.data.issues,
      })
    )
  }
  assert.equal((await executions()).length, initialRuns + 3)
  await synchronize(container, "pull")
  assert.equal((await executions()).length, initialRuns + 3)
  console.log(
    "PASS stored workflow per changed batch and none on unchanged sync."
  )
  const onEdit = require(
    path.join(root, ".medusa/server/src/subscribers/google-sheet-edited")
  ).default
  const id = "3e029fb6-5493-4ef6-9650-cc700d6ff122"
  await onEdit({ container, event: { data: { id } } })
  const notified = (await executions()).filter(
    (run) => run.context.data.payload.trigger === id
  )
  assert.equal(notified.length, 1)
  assert.deepEqual(notified[0].context.data.payload.changes, [])
  assert.deepEqual(Object.keys(notified[0].context.data.invoke).sort(), [
    "report-sheet-sync-status",
    "save-sync-and-patch-sheet",
    "sync-base-prices",
    "sync-stock-quantities",
  ])
  console.log(
    "PASS a no-op notification has one trace with four independent step results."
  )
  await inventory.createReservationItems({ ...pair, quantity: 3 })
  const [prior] = await catalog(container, options)
  const pricing = container.resolve(Modules.PRICING)
  const priceInput = (amount) => ({
    priceSetId: prior.priceSetId,
    prices: [{ id: prior.priceId, currency_code: "inr", amount }],
  })
  const listPrices = pricing.listPrices
  let injected = false
  pricing.listPrices = async function (filters, config, ctx) {
    const result = await listPrices.call(this, filters, config, ctx)
    if (ctx?.transactionManager && !injected) {
      injected = true
      await pricing.addPrices(priceInput(150))
    }
    return result
  }
  try {
    await assert.rejects(
      applyValue(container, options, prior, prior, "price", 120, null),
      (error) => error.code === "40001"
    )
  } finally {
    pricing.listPrices = listPrices
  }
  assert.equal((await catalog(container, options))[0].price, 150)
  await pricing.addPrices(priceInput(100))
  const getLevel = inventory.retrieveInventoryLevelByItemAndLocation
  injected = false
  inventory.retrieveInventoryLevelByItemAndLocation = async function (
    id,
    location,
    ctx
  ) {
    const result = await getLevel.call(this, id, location, ctx)
    if (ctx?.transactionManager && !injected) {
      injected = true
      await inventory.updateInventoryLevels({ ...pair, stocked_quantity: 17 })
    }
    return result
  }
  try {
    await assert.rejects(
      applyValue(container, options, prior, prior, "qty", 13, null),
      (error) => error.code === "40001"
    )
  } finally {
    inventory.retrieveInventoryLevelByItemAndLocation = getLevel
  }
  assert.equal((await catalog(container, options))[0].qty, 17)
  await inventory.updateInventoryLevels({ ...pair, stocked_quantity: 10 })
  const addPrices = pricing.addPrices
  pricing.addPrices = async function (input, ctx) {
    await container
      .resolve(Modules.PRODUCT)
      .updateProductVariants(prior.variantId, { sku: "RENAMED" })
    return addPrices.call(this, input, ctx)
  }
  try {
    await assert.rejects(
      applyValue(container, options, prior, prior, "price", 130, null),
      /reassigned/
    )
  } finally {
    pricing.addPrices = addPrices
  }
  assert.equal((await catalog(container, options))[0].price, 100)
  await container
    .resolve(Modules.PRODUCT)
    .updateProductVariants(prior.variantId, { sku: prior.sku })
  await synchronize(container, "push")
  console.log(
    "PASS consecutive imports, concurrent native price and inventory writes, and rollback on SKU reassignment."
  )
  row()[1] = { userEnteredValue: { numberValue: 120 } }
  row()[2] = { userEnteredValue: { numberValue: 15 } }
  await runScheduled()
  assert.deepEqual((await status(container)).issues, [])
  let [native] = await catalog(container, options)
  assert.deepEqual([native.price, native.qty], [120, 15])
  const level = await inventory.retrieveInventoryLevelByItemAndLocation(
    item.id,
    warehouse.id
  )
  assert.equal(Number(level.reserved_quantity), 3)
  assert.equal(Number(level.available_quantity), 12)
  const prices = await container
    .resolve(Modules.PRICING)
    .listPrices({ price_set_id: [native.priceSetId] })
  assert.deepEqual(
    prices.map((p) => [p.currency_code, Number(p.amount)]).sort(),
    [
      ["inr", 120],
      ["usd", 20],
    ]
  )
  assert.equal(
    Number(
      (
        await inventory.retrieveInventoryLevelByItemAndLocation(
          item.id,
          second.id
        )
      ).stocked_quantity
    ),
    7
  )
  assert.equal(
    (await container.resolve(Modules.PRODUCT).retrieveProduct(product.id))
      .status,
    "draft"
  )
  await inventory.adjustInventory(item.id, warehouse.id, -2)
  row()[1] = { userEnteredValue: { numberValue: 140 } }
  await synchronize(container, "reconcile")
  await synchronize(container, "reconcile")
  ;[native] = await catalog(container, options)
  assert.deepEqual([native.price, native.qty], [140, 13])
  assert.equal(row()[2].userEnteredValue.numberValue, 13)
  await inventory.adjustInventory(item.id, warehouse.id, 4)
  await container.resolve(Modules.PRICING).addPrices({
    priceSetId: native.priceSetId,
    prices: [{ id: native.priceId, currency_code: "inr", amount: 148 }],
  })
  await synchronize(container, "reconcile")
  assert.deepEqual(
    row()
      .slice(1, 3)
      .map((c) => c.userEnteredValue.numberValue),
    [148, 17]
  )
  const {
    result: [release],
  } = await createProductsWorkflow(container).run({
    input: {
      products: [
        {
          title: "Publish for sheet",
          status: "draft",
          shipping_profile_id: profile.id,
          options: [{ title: "Size", values: ["One", "Two"] }],
          variants: [
            {
              title: "One",
              sku: "002",
              options: { Size: "One" },
              manage_inventory: false,
              prices: [{ currency_code: "inr", amount: 51 }],
            },
            {
              title: "Two",
              sku: "003",
              options: { Size: "Two" },
              manage_inventory: false,
              prices: [{ currency_code: "inr", amount: 42 }],
            },
          ],
        },
      ],
    },
  })
  await synchronize(container, "reconcile")
  assert.equal(sheets.get(0).length, 2)
  beforeBatch = (requests) => {
    if (requests.some((r) => r.deleteDuplicates)) {
      beforeBatch = () => {}
      sheets.get(0).push({
        values: [
          { userEnteredValue: { stringValue: "002" } },
          { userEnteredValue: { numberValue: 57 } },
        ],
      })
    }
  }
  await container
    .resolve(Modules.PRODUCT)
    .updateProducts(release.id, { status: "published" })
  await synchronize(container, "reconcile")
  await synchronize(container, "reconcile")
  const publications = sheets
    .get(0)
    .slice(1)
    .filter((r) =>
      ["002", "003"].includes(r.values[0]?.userEnteredValue?.stringValue)
    )
  assert.deepEqual(
    publications
      .map((r) => [
        r.values[0].userEnteredValue.stringValue,
        r.values[1].userEnteredValue.numberValue,
      ])
      .sort(),
    [
      ["002", 57],
      ["003", 42],
    ]
  )
  assert.equal((await catalog(container, options, "002"))[0].price, 57)
  console.log(
    "PASS simultaneous sheet entry and publication retained the editor's price and enrolled both SKUs once."
  )
  row()[2] = { userEnteredValue: { numberValue: 2 } }
  await synchronize(container, "pull")
  assert.match((await status(container)).issues[0].message, /reservations/)
  await assert.rejects(
    applyValue(
      container,
      options,
      { ...native, stockVersion: undefined },
      native,
      "qty",
      20,
      "2000-01-01T00:00:00Z"
    ),
    /moved/
  )
  const oldRuns = new Set((await executions()).map((run) => run.id))
  for (const entry of publications)
    entry.values[1].userEnteredValue.numberValue += 1
  await synchronize(container, "pull")
  const multi = (await executions()).filter((run) => !oldRuns.has(run.id))
  assert.equal(multi.length, 1)
  assert.deepEqual(
    multi[0].context.data.payload.changes.sort((a, b) =>
      a.sku.localeCompare(b.sku)
    ),
    [
      { sku: "002", field: "price", value: 58, target: "store" },
      { sku: "003", field: "price", value: 43, target: "store" },
    ]
  )
  assert.ok(!JSON.stringify(multi).includes("PRIVATE KEY"))
  assert.equal((await catalog(container, options, "002"))[0].price, 58)
  assert.equal((await catalog(container, options, "003"))[0].price, 43)
  console.log("PASS one stored workflow includes only the two changed SKUs.")
  // Lose the aggregate save after the native writes and their receipts commit.
  // A newer native price edit must survive replay of the interrupted import.
  row()[2] = { userEnteredValue: { numberValue: 17 } }
  row()[1] = { userEnteredValue: { numberValue: 149 } }
  const checkpointBinding = service.checkpointBinding
  service.checkpointBinding = async () => {
    throw Error("simulated checkpoint outage")
  }
  try {
    await assert.rejects(synchronize(container, "pull"), /checkpoint outage/)
  } finally {
    service.checkpointBinding = checkpointBinding
  }
  assert.equal((await service.listSheetSyncEdits({})).length, 1)
  await pricing.addPrices(priceInput(151))
  await synchronize(container, "reconcile")
  assert.equal(row()[1].userEnteredValue.numberValue, 151)
  assert.equal((await service.listSheetSyncEdits({})).length, 0)
  await pricing.addPrices(priceInput(148))
  await synchronize(container, "reconcile")
  console.log(
    "PASS native journal recovery preserved a later native price edit and consumed its receipt."
  )
  connection.revision = 2
  trashed = true
  const beforeTrashChecks = sheetsRequests
  for (const verifyOnly of [true, false])
    await assert.rejects(
      changeSettings(container, connection, verifyOnly),
      /in Google Drive trash/
    )
  for (const direction of ["pull", "push", "reconcile", "store-event"])
    await assert.rejects(
      synchronize(container, direction),
      /in Google Drive trash/
    )
  assert.equal(sheetsRequests, beforeTrashChecks)
  assert.match((await status(container)).lastError, /in Google Drive trash/)
  trashed = false
  const verified = await changeSettings(container, connection, true)
  assert.equal(verified.verified, true)
  assert.ok(Number.isFinite(Date.parse(verified.verifiedAt)))
  assert.equal((await readSettings(container)).revision, 2)
  await assert.rejects(
    changeSettings(container, { ...connection, sheetId: 99 }),
    /selected tab could not be found/
  )
  await changeSettings(container, connection)
  const display = await readSettings(container)
  assert.equal(display.serviceAccountEmail, "fixture@example.test")
  assert.ok(!JSON.stringify(display).includes(secret))
  assert.ok(!JSON.stringify(display).includes("PRIVATE KEY"))
  assert.equal((await runtime(container)).id, initialId)
  assert.equal((await runtime(container)).credentials.private_key, privateKey)
  const stored = JSON.stringify(
    await service.listSheetSyncConfigurations({ id: "default" })
  )
  assert.ok(!stored.includes(secret) && !stored.includes("PRIVATE KEY"))
  await assert.rejects(changeSettings(container, connection), /changed since/)
  await changeSettings(container, {
    ...connection,
    revision: 3,
    serviceAccountJson: "",
    webhookSecret: "",
  })
  assert.equal((await runtime(container)).config.webhookSecret, secret)
  const behavior = {
    section: "sync",
    revision: 4,
    locationId: warehouse.id,
    currencyCode: "inr",
    twoWay: false,
    automatic: false,
  }
  await assert.rejects(
    changeSettings(container, { ...behavior, locationId: "missing" }),
    /existing stock location/
  )
  await changeSettings(container, behavior)
  row()[1] = { userEnteredValue: { numberValue: 163 } }
  for (const source of ["reconcile", "store-event"])
    await synchronize(container, source)
  assert.equal((await catalog(container, options))[0].price, 148)
  await synchronize(container, "pull")
  assert.equal((await catalog(container, options))[0].price, 163)
  await changeSettings(container, {
    ...behavior,
    revision: 5,
    locationId: second.id,
  })
  assert.equal((await status(container)).initialized, false)
  assert.notEqual((await runtime(container)).id, initialId)
  if (!(await currencies.listCurrencies({ code: ["kwd"] })).length)
    await currencies.createCurrencies({
      code: "kwd",
      symbol: "KD",
      symbol_native: "KD",
      name: "Kuwaiti dinar",
      decimal_digits: 3,
      rounding: 0,
    })
  await changeSettings(container, {
    ...behavior,
    revision: 6,
    currencyCode: "kwd",
    twoWay: true,
    automatic: true,
  })
  sheets.set(0, [])
  await synchronize(container, "push")
  row()[1] = { userEnteredValue: { stringValue: "45,477" } }
  await runScheduled()
  const [createdPrice] = await catalog(
    container,
    { ...options, currencyCode: "kwd" },
    "001"
  )
  assert.equal(createdPrice.price, 45477)
  assert.ok(createdPrice.priceId)
  // The catalog subscriber can reconcile between awaits. Publish the held
  // issue and the matching simulated sheet edit under the same sync lock.
  await locked(container, async () => {
    row()[1] = { userEnteredValue: { numberValue: 1.234 } }
    const activeBinding = (await runtime(container)).id
    const [heldRecord] = await service.listSheetSyncStates({
      id: activeBinding,
    })
    heldRecord.data.issues = [
      {
        sku: "001",
        field: "price",
        value: 1.234,
        attempts: 3,
        message:
          "Store update could not be verified. Check the worker logs and verify the store value.",
      },
    ]
    await service.updateSheetSyncStates({
      id: activeBinding,
      data: heldRecord.data,
    })
  })
  const priorRuns = (await executions()).length
  await runScheduled()
  assert.equal((await executions()).length, priorRuns)
  await synchronize(container, "pull")
  await synchronize(container, "pull")
  assert.equal((await executions()).length, priorRuns + 1)
  assert.equal(
    (await status(container)).issues.some(
      (i) => i.sku === "001" && i.field === "price"
    ),
    false
  )
  console.log(
    "PASS manual pull rechecks a held field once and scheduled sync leaves it alone."
  )
  const [kwd] = await catalog(
    container,
    { ...options, currencyCode: "kwd" },
    "001"
  )
  assert.equal(kwd.price, 1.234)
  assert.equal(kwd.priceId, createdPrice.priceId)
  const siblings = await pricing.listPrices({ price_set_id: [kwd.priceSetId] })
  assert.deepEqual(
    siblings.map((p) => [p.currency_code, Number(p.amount)]).sort(),
    [
      ["inr", 163],
      ["kwd", 1.234],
      ["usd", 20],
    ]
  )
  console.log(
    "PASS created a missing base price, updated the same ID, and preserved sibling prices."
  )
  await pricing.addPrices({
    priceSetId: kwd.priceSetId,
    prices: [{ id: kwd.priceId, currency_code: "kwd", amount: 2.345 }],
  })
  await synchronize(container, "reconcile")
  assert.equal(row()[1].userEnteredValue.numberValue, 2.345)
  console.log(
    "PASS the selected native currency precision in both directions for KWD."
  )
  let lateExport
  beforeBatch = (requests) => {
    if (requests[0]?.duplicateSheet) {
      lateExport = structuredClone(requests)
      beforeBatch = () => {}
      throw Error("simulated timeout before Google committed the export")
    }
  }
  await assert.rejects(synchronize(container, "push"), /Sync failed/)
  const pending = (await status(container)).pendingExport
  assert.ok(pending)
  row()[1] = { userEnteredValue: { numberValue: 3.456 } }
  await assert.rejects(synchronize(container, "push"), /Sheet changed/)
  await synchronize(container, "push", pending)
  assert.equal((await status(container)).pendingExport, null)
  await assert.rejects(
    GoogleAuth.prototype.request({
      url: "fixture:batchUpdate",
      data: { requests: lateExport },
    }),
    /ID already exists/
  )
  assert.equal(row()[1].userEnteredValue.numberValue, 3.456)
  await synchronize(container, "pull")
  await synchronize(container, "push")
  assert.equal(row()[1].userEnteredValue.numberValue, 3.456)
  console.log(
    "PASS confirmed export cancellation preserved edits, fenced the delayed batch and allowed a fresh export."
  )
  const textCell = (stringValue) => ({ userEnteredValue: { stringValue } })
  const current = sheets.get(0)
  const reordered = [current[0], ...current.slice(1).reverse()]
  sheets.set(
    0,
    reordered.map(({ values: [sku, price, qty] }, i) => ({
      values: [
        textCell(i ? String(i) : "Sr No"),
        sku,
        textCell(
          i
            ? "Notes for " + sku.userEnteredValue.stringValue
            : "Part Discripition"
        ),
        price,
        qty,
      ],
    }))
  )
  sheets.get(0)[0].values[3] = textCell("Client rate")
  assert.deepEqual(
    (await listWorksheetColumns(container)).columns.map((c) => c.header),
    ["Sr No", "SKU", "Part Discripition", "Client rate", "Warehouse (Qty)"]
  )
  sheets
    .get(0)[0]
    .values.push(textCell("Sync status"), textCell("Import result"))
  assert.ok(
    (await listWorksheetColumns(container)).statusColumns.some(
      (c) => c.letter === "G" && c.header === "Import result"
    )
  )
  const mapped = {
    ...behavior,
    revision: 7,
    currencyCode: "kwd",
    automatic: true,
    twoWay: true,
    columns: ["B", "D", "E"],
    selectedHeaders: ["SKU", "Client rate", "Warehouse (Qty)"],
    statusColumn: "G",
    selectedStatusHeader: "Import result",
  }
  const previousId = (await runtime(container)).id
  await assert.rejects(synchronize(container, "pull"), /Expected.*A1/)
  await assert.rejects(
    changeSettings(container, { ...mapped, columns: ["B", "D", "B"] }),
    /different column/
  )
  await assert.rejects(
    changeSettings(container, { ...mapped, columns: ["B", "C", "E"] }),
    /headers changed/
  )
  await assert.rejects(
    changeSettings(container, {
      ...mapped,
      statusColumn: "B",
      selectedStatusHeader: "SKU",
    }),
    /different column for Sync status/
  )
  await assert.rejects(
    changeSettings(container, { ...mapped, selectedStatusHeader: "Old title" }),
    /Sync status header changed/
  )
  await changeSettings(container, mapped)
  assert.deepEqual((await readSettings(container)).statusColumn, {
    letter: "G",
    header: "Import result",
  })
  assert.equal((await runtime(container)).id, previousId)
  assert.deepEqual((await readSettings(container)).columns, mapped.columns)
  const mappedRow = () =>
    sheets
      .get(0)
      .find((r) => r.values[1]?.userEnteredValue?.stringValue === "001").values
  mappedRow()[3] = textCell("45,477")
  mappedRow()[4] = textCell("1,234")
  await synchronize(container, "reconcile")
  const [edited] = await catalog(
    container,
    { ...options, currencyCode: "kwd" },
    "001"
  )
  assert.deepEqual([edited.price, edited.qty], [45477, 1234])
  assert.equal(
    mappedRow()[6].userEnteredValue.stringValue,
    "Price synced. Quantity synced"
  )
  assert.equal(mappedRow()[5]?.userEnteredValue, undefined)
  assert.equal(
    sheets.get(0)[0].values[6].userEnteredValue.stringValue,
    "Import result"
  )
  mappedRow()[3] = { userEnteredValue: { numberValue: 4.321 } }
  mappedRow()[4] = { userEnteredValue: { numberValue: 1 } }
  await synchronize(container, "pull")
  assert.match(
    mappedRow()[6].userEnteredValue.stringValue,
    /Price synced.*Quantity failed.*reservations/
  )
  mappedRow()[4] = { userEnteredValue: { numberValue: 21 } }
  await synchronize(container, "pull")
  assert.equal(
    mappedRow()[6].userEnteredValue.stringValue,
    "Price synced. Quantity synced"
  )
  await inventory.adjustInventory(item.id, warehouse.id, 2)
  await synchronize(container, "reconcile")
  assert.equal(mappedRow()[4].userEnteredValue.numberValue, 23)
  const layout = () =>
    sheets.get(0).map((r) => [0, 1, 2].map((i) => r.values[i]))
  const before = structuredClone(layout())
  await synchronize(container, "push")
  assert.deepEqual(layout(), before)
  const initialSettings = await readSettings(container)
  assert.equal(initialSettings.sortBySku, false)
  assert.equal(initialSettings.serialColumn, null)
  await assert.rejects(
    changeSettings(container, {
      ...mapped,
      revision: initialSettings.revision,
      serialColumn: "B",
      selectedSerialHeader: "SKU",
    }),
    /different column for serial/
  )
  await assert.rejects(
    changeSettings(container, {
      ...mapped,
      revision: initialSettings.revision,
      serialColumn: "A",
      selectedSerialHeader: "Old",
    }),
    /serial number header changed/
  )
  await changeSettings(container, {
    ...mapped,
    revision: initialSettings.revision,
    sortBySku: true,
    removeBlankRows: true,
    colorSyncStatus: true,
    serialColumn: "A",
    selectedSerialHeader: "Sr No",
  })
  assert.equal((await readSettings(container)).sortBySku, true)
  const sorted = [
    before[0],
    ...before
      .slice(1)
      .sort((a, b) =>
        a[1].userEnteredValue.stringValue.localeCompare(
          b[1].userEnteredValue.stringValue
        )
      ),
  ]
  assert.notDeepEqual(sorted, before)
  sheets.get(0).splice(2, 0, { values: [] }, { values: [textCell("20")] })
  sheets.get(0).push({ values: [textCell("100")] })
  const runsBeforeSort = (await executions()).length
  await synchronize(container, "reconcile")
  sorted.slice(1).forEach((r, i) => {
    r[0] = { userEnteredValue: { numberValue: i + 1 } }
  })
  assert.deepEqual(layout(), sorted)
  assert.deepEqual((await readSettings(container)).serialColumn, {
    letter: "A",
    header: "Sr No",
  })
  await synchronize(container, "reconcile")
  assert.equal((await readSettings(container)).removeBlankRows, true)
  assert.equal((await readSettings(container)).colorSyncStatus, true)
  const blank = { values: [textCell("99"), {}, textCell("Keep this note")] }
  sheets.get(0).push(blank)
  await synchronize(container, "reconcile")
  assert.equal(blank.values[0].userEnteredValue, undefined)
  assert.equal(blank.values[2].userEnteredValue.stringValue, "Keep this note")
  sheets.get(0).pop()
  assert.equal((await executions()).length, runsBeforeSort)
  console.log(
    "PASS optional whole-row SKU sorting preserves merchant columns and creates no store edits."
  )
  process.env.SHEETS_OAUTH_CLIENT_ID = "fixture-client"
  process.env.SHEETS_OAUTH_CLIENT_SECRET = "fixture-secret"
  process.env.SHEETS_OAUTH_REDIRECT_URI =
    "http://localhost:9074/app/settings/google-sheets-sync"
  const oauthInput = {
    ...connection,
    section: "oauth-start",
    revision: (await readSettings(container)).revision,
  }
  const { url } = await changeSettings(container, oauthInput, false, "staff1")
  const params = new URL(url).searchParams
  assert.equal(params.get("code_challenge_method"), "S256")
  assert.equal(params.get("access_type"), "offline")
  const finish = {
    section: "oauth-finish",
    state: params.get("state"),
    code: "fixture-code",
  }
  await assert.rejects(
    changeSettings(container, finish, false, "staff2"),
    /expired/
  )
  await assert.rejects(
    changeSettings(container, { ...finish, state: "wrong" }, false, "staff1"),
    /expired/
  )
  const { OAuth2Client } = require("google-auth-library")
  const originalToken = OAuth2Client.prototype.getToken
  const originalRequest = OAuth2Client.prototype.request
  try {
    OAuth2Client.prototype.getToken = async ({ code, codeVerifier }) => {
      assert.equal(code, finish.code)
      assert.equal(
        require("node:crypto")
          .createHash("sha256")
          .update(codeVerifier)
          .digest("base64url"),
        params.get("code_challenge")
      )
      return { tokens: { refresh_token: "test-refresh-private" } }
    }
    OAuth2Client.prototype.request = GoogleAuth.prototype.request
    await changeSettings(container, finish, false, "staff1")
    await assert.rejects(
      changeSettings(container, finish, false, "staff1"),
      /expired/
    )
    const display = await readSettings(container)
    assert.equal(display.googleAccountConnected, true)
    assert.equal(display.serviceAccountEmail, null)
    assert.ok(!JSON.stringify(display).includes("test-refresh-private"))
    assert.ok(
      !JSON.stringify(await service.listSheetSyncConfigurations({})).includes(
        "test-refresh-private"
      )
    )
    await synchronize(container, "pull")
    await changeSettings(container, {
      section: "disconnect",
      revision: display.revision,
    })
    assert.equal((await runtime(container)).credentials, undefined)
    assert.equal((await status(container)).initialized, true)
  } finally {
    OAuth2Client.prototype.getToken = originalToken
    OAuth2Client.prototype.request = originalRequest
  }
  console.log(
    "PASS offline Google consent with PKCE, actor/state binding, single-use callback, encrypted replacement and disconnect"
  )
  console.log(
    "PASS B/D/E mapping retains enrollment, rejects wrong headers, imports both fields and preserves merchant cells and row order on export."
  )
  console.log(
    "PASS persisted and verified settings, encrypted credentials, stale revision, live mode and location changes."
  )
  console.log(
    "PASS draft edits, Warehouse binding, sibling currency and location isolation, stock decreases and restocks, two-way price updates, automatic publication enrollment, replay and conflict."
  )
}
