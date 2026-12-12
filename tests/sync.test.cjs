const { test } = require("node:test")
const assert = require("node:assert/strict")
const { createHmac } = require("node:crypto")
const {
  push,
  pull,
  abandonExport,
} = require("../.medusa/server/src/sync/engine")
const { verifyNotification } = require("../.medusa/server/src/sync/notify")
const { initialState } = require("../.medusa/server/src/sync/types")
const { Conflict } = require("../.medusa/server/src/sync/catalog")
const {
  cellValue,
  sheetNumber,
  validNumber,
} = require("../.medusa/server/src/sync/grid")

function fixture() {
  const options = { headers: ["SKU", "Price (INR)", "Office (Qty)"] }
  const state = initialState(),
    copies = new Map(),
    writes = []
  const native = {
    sku: "001",
    variantId: "v",
    priceSetId: "ps",
    priceId: "p",
    levelId: "l",
    itemId: "i",
    price: 100,
    qty: 10,
  }
  const titles = new Map()
  let grid = []
  const workbook = {
    read: async (id) => ({
      grid: structuredClone(id ? copies.get(id) : grid),
      rows: 100,
      title: titles.get(id) || "Sheet",
    }),
    hasBackup: async (id) => copies.has(id),
    cancelBatch: async (plan) => {
      if (copies.has(plan.backupId))
        return titles.get(plan.backupId) === "Cancelled " + plan.backupTitle
      titles.set(plan.backupId, "Cancelled " + plan.backupTitle)
      copies.set(plan.backupId, [])
      return true
    },
    export: async (plan) => {
      if (copies.has(plan.backupId)) throw Error("Duplicate backup ID")
      titles.set(plan.backupId, plan.backupTitle)
      copies.set(plan.backupId, structuredClone(grid))
      grid = [
        options.headers,
        ...plan.catalog.map((r) => [r.sku, r.price, r.qty]),
      ]
    },
    writeChanges: async (plan) => {
      titles.set(plan.backupId, plan.backupTitle)
      copies.set(plan.backupId, structuredClone(grid))
      for (const patch of plan.patches)
        grid[patch.rowIndex][patch.field === "price" ? 1 : 2] = patch.after
      grid.push(...plan.additions.map((r) => [r.sku, r.price, r.qty]))
    },
    removeBackup: async (id) => copies.delete(id),
  }
  const ops = {
    scheduled: true,
    checkpoint: async () => {},
    workbook,
    catalog: async () => [structuredClone(native)],
    save: async () => {},
    apply: async (b, c, field, value) => {
      writes.push([field, value])
      native[field] = value
    },
  }
  return {
    state,
    native,
    grid: () => grid,
    writes,
    ops,
    options,
    copies,
    push: () => push(state, options, ops),
    pull: () => pull(state, options, ops),
  }
}
test("manual push establishes a baseline; a price edit after fulfillment leaves native stock alone", async () => {
  const f = fixture()
  await f.pull()
  assert.deepEqual(f.grid(), [])
  await f.push()
  assert.deepEqual(f.grid()[1], ["001", 100, 10])
  f.native.qty = 8
  f.grid()[1][1] = 125
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [["price", 125]])
  assert.equal(f.grid()[1][2], 8)
  await f.pull()
  assert.deepEqual(f.writes, [["price", 125]])
})
test("an unimported sheet edit blocks export; duplicates and blanks never write", async () => {
  const f = fixture()
  await f.push()
  f.grid()[1][2] = 0
  await assert.rejects(f.push(), /unimported/)
  f.grid().push([...f.grid()[1]])
  await f.pull()
  assert.equal(f.writes.length, 0)
  assert.equal(f.state.issues.length, 2)
  f.grid().pop()
  f.grid()[1][1] = null
  await f.pull()
  assert.deepEqual(f.writes, [["qty", 0]])
})
test("a backup preserves a concurrent human edit at export time", async () => {
  const f = fixture()
  await f.push()
  const write = f.ops.workbook.export
  f.ops.workbook.export = async (plan) => {
    f.grid()[1][1] = 245
    await write(plan)
  }
  await f.push()
  assert.ok(f.state.backup)
  assert.equal([...f.copies.values()][0][1][1], 245)
  await f.pull()
  assert.equal(f.writes.length, 0)
})
test("a worker crash after a native write cannot replay a fulfilled stock count", async () => {
  const f = fixture()
  await f.push()
  f.grid()[1][2] = 15
  f.ops.apply = async () => {
    f.native.qty = 15
  }
  f.ops.checkpoint = async (receipt) => {
    if (receipt.applied) throw Error("lost acknowledgement")
  }
  await assert.rejects(f.pull(), /acknowledgement/)
  f.ops.checkpoint = async () => {}
  f.native.qty = 13
  f.ops.apply = async () => assert.fail("must not replay")
  await f.pull()
  await f.pull()
  assert.equal(f.native.qty, 13)
  assert.match(f.state.issues[0].message, /Interrupted/)
})
test("accepted values can be revisited and stock conflicts leave price independent", async () => {
  const f = fixture()
  await f.push()
  const apply = f.ops.apply
  f.ops.apply = async (b, c, field, v, s) => {
    if (field === "qty") throw new Conflict("reserved")
    await apply(b, c, field, v, s)
  }
  f.grid()[1] = ["001", 120, 1]
  await f.pull()
  await f.pull()
  f.grid()[1][1] = 100
  await f.pull()
  assert.deepEqual(f.writes, [
    ["price", 120],
    ["price", 100],
  ])
  assert.equal(f.state.issues[0].message, "reserved")
})
test("signed wakeups bind the workbook, tab, UUID and timestamp", () => {
  const config = {
    spreadsheetId: "file",
    sheetId: 0,
    webhookSecret: "x".repeat(40),
  }
  const body = {
    spreadsheetId: "file",
    sheetId: 0,
    time: Date.now(),
    id: "c65d66a4-bc91-4c7a-aeef-0768a5926488",
  }
  const sig = createHmac("sha256", config.webhookSecret)
    .update([body.spreadsheetId, 0, body.time, body.id].join("\n"))
    .digest("hex")
  assert.equal(verifyNotification(config, body, sig), body.id)
  assert.equal(verifyNotification(config, { ...body, sheetId: 1 }, sig), null)
  assert.equal(verifyNotification(config, body, "bad"), null)
  assert.equal(verifyNotification(config, body, sig, body.time + 400000), null)
})
test("cell values reject formulas, dates, fractional stock and negative prices", () => {
  assert.deepEqual(cellValue({ userEnteredValue: { formulaValue: "=1+2" } }), {
    invalid: true,
  })
  assert.deepEqual(
    cellValue({
      userEnteredValue: { numberValue: 1 },
      effectiveFormat: { numberFormat: { type: "DATE" } },
    }),
    { invalid: true }
  )
  assert.equal(validNumber("qty", 1.2), false)
  assert.equal(validNumber("price", -1), false)
  assert.equal(validNumber("price", 100.01), true)
  assert.equal(validNumber("qty", 0), true)
})

test("recovery never deletes a different tab that has the pending backup ID", async () => {
  const f = fixture()
  f.state.exportPlan = {
    backupId: 19,
    backupTitle: "Sync backup unique",
    before: "",
    catalog: [],
  }
  f.copies.set(19, [])
  await assert.rejects(f.pull(), /expected backup tab/)
  assert.ok(f.copies.has(19))
  assert.equal(f.state.baseline, null)
})

test("restocks, price changes and new publications reconcile once across row gaps", async () => {
  const f = fixture()
  await f.push()
  const fresh = { ...f.native, sku: "002", variantId: "v2", published: false }
  f.ops.catalog = async () => structuredClone([f.native, fresh])
  f.grid().splice(1, 0, [null, null, null])
  f.native.price = 92
  f.native.qty = 17
  await f.pull()
  assert.deepEqual(f.grid().slice(1), [
    [null, null, null],
    ["001", 92, 17],
  ])
  fresh.published = true
  const write = f.ops.workbook.writeChanges
  f.ops.workbook.writeChanges = async (plan) => {
    await write(plan)
    throw Error("lost response")
  }
  await assert.rejects(f.pull(), /lost response/)
  f.ops.workbook.writeChanges = write
  await f.pull()
  await f.pull()
  assert.deepEqual(f.grid().slice(2), [
    ["001", 92, 17],
    ["002", 100, 10],
  ])
  assert.equal(f.state.baseline.length, 2)
  assert.deepEqual(f.writes, [])
})

test("one-way skips automatic exports and SKU additions while both manual directions still work", async () => {
  const f = fixture()
  f.options.twoWay = false
  await f.push()
  f.native.qty = 8
  const fresh = { ...f.native, sku: "002", variantId: "v2", published: true }
  f.ops.catalog = async () => structuredClone([f.native, fresh])
  f.grid()[1][1] = 94
  await f.pull()
  assert.deepEqual(f.grid().slice(1), [["001", 94, 10]])
  assert.deepEqual(f.writes, [["price", 94]])
  await f.push()
  assert.deepEqual(f.grid().slice(1), [
    ["001", 94, 8],
    ["002", 100, 8],
  ])
})

test("a conflicting price is held while a native count of zero reaches the sheet", async () => {
  const f = fixture()
  await f.push()
  f.native.price = 111
  f.native.qty = 0
  f.grid()[1][1] = 105
  await f.pull()
  assert.deepEqual(f.grid()[1], ["001", 105, 0])
  assert.equal(f.native.price, 111)
  assert.match(f.state.issues[0].message, /105.*111/)
  f.grid()[1][1] = 111
  await f.pull()
  assert.deepEqual(f.state.issues, [])
})

test("a concurrent row reorder preserves the displaced count and prevents a wrong-SKU import", async () => {
  const f = fixture()
  const other = { ...f.native, sku: "002", variantId: "v2", qty: 21 }
  f.ops.catalog = async () => structuredClone([f.native, other])
  await f.push()
  f.native.qty = 8
  const write = f.ops.workbook.writeChanges
  f.ops.workbook.writeChanges = async (plan) => {
    ;[f.grid()[1], f.grid()[2]] = [f.grid()[2], f.grid()[1]]
    await write(plan)
  }
  await f.pull()
  f.ops.workbook.writeChanges = write
  await f.pull()
  assert.deepEqual(f.writes, [])
  assert.equal(f.grid()[2][2], 8)
  assert.ok(f.state.backup)
  assert.match(f.state.issues[0].message, /previous value/)
  assert.equal([...f.copies.values()][0][1][2], 21)
})

test("removal or reuse never applies a stale edit; a manual export keeps the edited original", async () => {
  for (const replacement of [false, true]) {
    const f = fixture()
    await f.push()
    f.grid()[1][1] = 141
    f.ops.catalog = async () =>
      replacement ? [{ ...f.native, variantId: "replacement", price: 70 }] : []
    await f.pull()
    assert.deepEqual(f.writes, [])
    assert.match(f.state.issues[0].message, /removed or reassigned/)
    await f.push()
    assert.equal([...f.copies.values()][0][1][1], 141)
    assert.deepEqual(f.grid().slice(1), replacement ? [["001", 70, 10]] : [])
  }
})

test("a missing native mapping is reported and a blank does not suppress a later restock", async () => {
  const f = fixture()
  await f.push()
  f.grid()[1][2] = null
  await f.pull()
  f.native.qty = 18
  await f.pull()
  assert.equal(f.grid()[1][2], 18)
  f.native.qty = null
  f.native.levelId = ""
  f.native.price = null
  f.native.priceId = ""
  await f.pull()
  assert.deepEqual(f.state.issues.map((i) => i.field).sort(), ["price", "qty"])
})
test("numeric sheet text supports international and Indian grouping without guessing malformed values", () => {
  for (const [text, expected] of [
    ["45,477", 45477],
    [" 1,23,456.50 ", 123456.5],
    ["1,234,567.89", 1234567.89],
    ["45477", 45477],
    ["0", 0],
    ["00,001", 1],
  ])
    assert.equal(sheetNumber(text), expected)
  for (const text of [
    "",
    "45,47",
    "4,,477",
    "1,234,56",
    "12.345,67",
    "1e3",
    "1,000.00000000000000001",
    "9007199254740993",
  ])
    assert.equal(sheetNumber(text), text)
})

test("grouped text imports once and a later native change updates the same cell", async () => {
  const f = fixture()
  await f.push()
  f.grid()[1][1] = "45,477"
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [["price", 45477]])
  f.native.price = 46000
  await f.pull()
  assert.equal(f.grid()[1][1], 46000)
  assert.equal(f.state.baseline[0].price, 46000)
  assert.deepEqual(f.state.issues, [])
  assert.equal(f.copies.size, 0)
})

test("currency precision and accepting a native zero", async () => {
  assert.equal(validNumber("price", 1.234, 3), true)
  assert.equal(validNumber("price", 1.23, 0), false)
  const f = fixture()
  f.options.currencyDigits = 3
  await f.push()
  f.grid()[1][1] = 1.234
  await f.pull()
  assert.equal(f.native.price, 1.234)
  f.native.price = 0
  f.grid()[1][1] = 101
  await f.pull()
  f.grid()[1][1] = 0
  await f.pull()
  assert.equal(f.state.baseline[0].price, 0)
  assert.deepEqual(f.state.issues, [])
})
test("pre-entered published SKUs enroll once and preserve the operator's edits", async () => {
  const f = fixture()
  await f.push()
  const fresh = { ...f.native, sku: "002", variantId: "v2", published: true }
  f.ops.catalog = async () => structuredClone([f.native, fresh])
  f.grid().push(["002", 120, 12])
  await f.pull()
  assert.deepEqual(f.writes, [
    ["price", 120],
    ["qty", 12],
  ])
  assert.equal(f.state.baseline.length, 2)
  assert.equal(f.grid().length, 3)
})
test("one-way recovery fences a failed outbound write and imports an unrelated change", async () => {
  const f = fixture()
  await f.push()
  f.native.qty = 18
  f.ops.workbook.writeChanges = async () => {
    throw Error("unavailable")
  }
  await assert.rejects(f.pull(), /unavailable/)
  f.options.twoWay = false
  f.grid()[1][1] = 220
  await f.pull()
  assert.equal(f.native.price, 220)
  assert.equal(f.grid()[1][2], 10)
  assert.equal(f.state.sheetPlan, null)
})
test("abandoning an interrupted export preserves sheet edits and fences a late request", async () => {
  const f = fixture(),
    send = f.ops.workbook.export
  f.ops.workbook.export = async () => {
    throw Error("unavailable")
  }
  await assert.rejects(f.push(), /unavailable/)
  const plan = f.state.exportPlan
  f.grid().push(f.options.headers, ["human", 4, 2])
  await assert.rejects(abandonExport(f.state, f.ops, "old-export"), /changed/)
  await abandonExport(f.state, f.ops, plan.backupTitle)
  assert.equal(f.state.exportPlan, null)
  await assert.rejects(send(plan), /Duplicate/)
  assert.deepEqual(f.grid()[1], ["human", 4, 2])
  f.grid().splice(1)
  f.ops.workbook.export = send
  await f.push()
  assert.equal(f.state.baseline.length, 1)
})
test("a paste writes one full checkpoint plus two small receipts per edit", async () => {
  const f = fixture()
  f.ops.catalog = async () =>
    Array.from({ length: 1000 }, (_, i) => ({
      ...f.native,
      sku: "sku-" + i,
      variantId: "v-" + i,
    }))
  await f.push()
  let saves = 0,
    receipts = 0
  f.ops.save = async () => {
    saves++
  }
  f.ops.checkpoint = async (r) => {
    assert.ok(JSON.stringify(r).length < 400)
    receipts++
  }
  for (let i = 1; i <= 1000; i++) f.grid()[i][1] = 110
  await f.pull()
  assert.equal(saves, 1)
  assert.equal(receipts, 2000)
})

test("catalog notifications coalesce by delivery window and recover from an enqueue failure", async (t) => {
  const {
    queueCatalogReconciliation,
    catalogReconciliation,
  } = require("../.medusa/server/src/sync/catalog-events")
  let now = 4000,
    fail = false
  t.mock.method(Date, "now", () => now)
  const jobs = []
  const bus = {
    emit: async (event, options) => {
      if (fail) throw Error("queue down")
      jobs.push({ event, options })
    },
  }
  const scope = { resolve: () => bus }
  await Promise.all(
    Array.from({ length: 100 }, () => queueCatalogReconciliation(scope))
  )
  assert.equal(jobs.length, 1)
  assert.equal(jobs[0].event.name, catalogReconciliation)
  assert.equal(jobs[0].options.delay, 2000)
  now += 2100
  fail = true
  await assert.rejects(queueCatalogReconciliation(scope), /queue down/)
  fail = false
  await queueCatalogReconciliation(scope)
  assert.equal(jobs.length, 2)
  assert.notEqual(jobs[0].options.jobId, jobs[1].options.jobId)
})

test("only an explicit retry can resume the selected held price and retain its ID", async () => {
  for (const message of [
    "Base price mapping is missing or changed.",
    "Interrupted store write. Verify the native value before submitting a new edit.",
  ]) {
    const f = fixture()
    f.native.price = null
    f.native.priceId = ""
    await f.push()
    f.grid()[1][1] = 7250
    f.state.issues = [{ sku: "001", field: "price", value: 7250, message }]
    await f.pull()
    assert.deepEqual(f.writes, [])
    f.ops.retryPrice = { sku: "001", value: 7250 }
    const apply = f.ops.apply
    f.ops.apply = async (b, c, ...args) => {
      c.priceId = f.native.priceId = "new"
      await apply(b, c, ...args)
    }
    await f.pull()
    delete f.ops.retryPrice
    await f.pull()
    assert.deepEqual(f.writes, [["price", 7250]])
    assert.equal(f.state.baseline[0].priceId, "new")
    assert.deepEqual(f.state.issues, [])
  }
})
test("interrupted creation accepts a matching committed price or holds a failed creation", async () => {
  for (const committed of [true, false]) {
    const f = fixture()
    f.native.price = null
    f.native.priceId = ""
    await f.push()
    f.grid()[1][1] = 7250
    let attempts = 0
    f.ops.apply = async () => {
      attempts++
      if (committed) {
        f.native.price = 7250
        f.native.priceId = "new"
      }
      throw Object.assign(Error("interrupted"), { code: "ETIMEDOUT" })
    }
    await f.pull()
    await f.pull()
    await f.pull()
    assert.equal(attempts, 1)
    if (committed) {
      assert.deepEqual(f.state.issues, [])
      assert.equal(f.state.baseline[0].priceId, "new")
    } else assert.match(f.state.issues[0].message, /timed out/)
  }
})
test("one workflow contains only changed fields across one or many SKUs", async () => {
  const f = fixture(),
    runs = []
  const products = ["001", "002", "003"].map((sku) => ({
    ...f.native,
    sku,
    variantId: sku,
  }))
  f.ops.catalog = async () => structuredClone(products)
  f.ops.apply = async (b, c, field, value) => {
    products.find((p) => p.sku === b.sku)[field] = value
  }
  f.ops.batch = async (changes, execute) => {
    runs.push(changes)
    for (const step of Object.values(execute)) await step()
  }
  await f.push()
  await f.pull()
  f.grid()[1][1] = 101
  f.grid()[1][2] = 0
  f.grid()[3][1] = 150
  await f.pull()
  await f.pull()
  f.grid()[2][2] = 22
  await f.pull()
  await f.pull()
  assert.deepEqual(runs, [
    [
      { sku: "001", field: "price", value: 101, target: "store" },
      { sku: "001", field: "qty", value: 0, target: "store" },
      { sku: "003", field: "price", value: 150, target: "store" },
    ],
    [{ sku: "002", field: "qty", value: 22, target: "store" }],
  ])
})
test("first count uses the live SKU link once, without a saved inventory mapping", async () => {
  const f = fixture()
  Object.assign(f.native, {
    sku: "LBE-5AC-GEN2",
    price: 7250,
    qty: 0,
    stockVersion: "2025-01-01T00:00:00.000Z",
  })
  await f.push()
  const prior = f.state.baseline[0]
  Object.assign(prior, {
    qty: null,
    itemId: "",
    levelId: "",
    stockVersion: undefined,
    stockProblem: "No inventory item is linked to this variant.",
  })
  f.state.issues = [
    {
      sku: f.native.sku,
      field: "qty",
      message:
        "Medusa has a stock level, but the plugin has no saved inventory mapping. Review the sync settings.",
    },
  ]
  f.grid()[1][2] = 100
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [["qty", 100]])
  assert.deepEqual(f.state.issues, [])
  const saved = f.state.baseline[0]
  assert.equal(saved.qty, 100)
  assert.equal("itemId" in saved, false)
  assert.equal("levelId" in saved, false)
})
test("a known count with missing IDs can sync, but a held write stays held", async () => {
  const f = fixture()
  await f.push()
  const prior = f.state.baseline[0]
  Object.assign(prior, { itemId: "", levelId: "" })
  f.state.issues = [
    { sku: "001", field: "qty", value: 20, message: "Unverified write" },
  ]
  f.grid()[1][2] = 20
  await f.pull()
  assert.deepEqual(f.writes, [])
  assert.equal(f.state.issues[0].message, "Unverified write")
  f.grid()[1][2] = 21
  await f.pull()
  assert.deepEqual(f.writes, [["qty", 21]])
  assert.equal(f.state.baseline[0].qty, 21)
})
test("stale inventory IDs are ignored and only the live variant link is used", async () => {
  const f = fixture()
  await f.push()
  Object.assign(f.state.baseline[0], {
    itemId: "old",
    levelId: "old",
    stockProblem: "Disabled",
  })
  f.grid()[1][2] = 15
  const apply = f.ops.apply
  f.ops.apply = async (before, current, ...args) => {
    assert.equal("levelId" in before, false)
    assert.equal("itemId" in before, false)
    assert.equal(current.itemId, "i")
    assert.equal(current.levelId, "l")
    return apply(before, current, ...args)
  }
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [["qty", 15]])
})
test("unacknowledged nonzero stock blocks only the quantity", async () => {
  const f = fixture()
  await f.push()
  f.state.baseline[0].qty = null
  f.grid()[1] = ["001", 7250, 100]
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [["price", 7250]])
  assert.match(f.state.issues[0].message, /store has 10/)
  assert.equal(f.state.issues.length, 1)
})
test("transient failure retries after increasing delays, without repeating quantity", async () => {
  const f = fixture()
  await f.push()
  const apply = f.ops.apply
  let attempts = 0
  f.ops.apply = async (b, c, field, ...args) => {
    if (field === "price") {
      attempts++
      throw Object.assign(Error("private"), { code: "40001" })
    }
    return apply(b, c, field, ...args)
  }
  f.grid()[1] = ["001", 123, 25]
  for (const minutes of [1, 2, 4]) {
    const now = Date.now()
    await f.pull()
    const issue = f.state.issues[0]
    assert.ok(issue.retryAt >= now + minutes * 60000)
    assert.doesNotMatch(issue.message, /private/)
    await f.pull()
    f.state.issues[0].retryAt = 0
  }
  await f.pull()
  await f.pull()
  assert.equal(attempts, 4)
  assert.match(f.state.issues[0].message, /limit reached/)
  assert.deepEqual(f.writes, [["qty", 25]])
})
test("legacy interrupted fields stay held until explicitly edited", async () => {
  for (const changed of [false, true]) {
    const f = fixture()
    await f.push()
    f.grid()[1] = ["001", 123, 25]
    f.state.issues = ["price", "qty"].map((field, i) => ({
      sku: "001",
      field,
      value: [123, 25][i],
      message:
        "Interrupted store write. Verify the native value before submitting a new edit.",
    }))
    if (changed) {
      f.native.price = 130
      f.native.qty = 7
    }
    await f.pull()
    await f.pull()
    assert.deepEqual(f.writes, [])
    assert.equal(f.state.issues.length, 2)
  }
})
test("catalog explains the exact stock check that blocked a quantity", async () => {
  const { catalog } = require("../.medusa/server/src/sync/catalog")
  const item = {
    inventory_item_id: "i",
    required_quantity: 1,
    inventory: {
      location_levels: [
        { id: "l", location_id: "office", stocked_quantity: 0 },
      ],
    },
  }
  const variant = {
    id: "v",
    sku: "001",
    manage_inventory: true,
    inventory_items: [item],
  }
  for (const [changes, problem] of [
    [{ manage_inventory: false }, /tracking is disabled/],
    [{ inventory_items: [] }, /No inventory item/],
    [{ inventory_items: [item, item] }, /Multiple inventory items/],
    [{ inventory_items: [{ ...item, required_quantity: 2 }] }, /one unit/],
    [
      { inventory_items: [{ ...item, inventory: { location_levels: [] } }] },
      /No stock level/,
    ],
  ]) {
    const scope = {
      resolve: () => ({
        graph: async () => ({ data: [{ ...variant, ...changes }] }),
      }),
    }
    const [row] = await catalog(scope, { locationId: "office" })
    assert.match(row.stockProblem, problem)
    assert.equal(row.qty, null)
  }
  const scope = {
    resolve: () => ({
      graph: async () => ({
        data: [variant, { ...variant, id: "v2", sku: "002" }],
      }),
    }),
  }
  for (const row of await catalog(scope, { locationId: "office" }))
    assert.match(row.stockProblem, /shared/)
})
test("a newer stock version blocks a pending retry even at the original count", async () => {
  const f = fixture()
  f.native.stockVersion = "v1"
  await f.push()
  f.grid()[1][2] = 20
  f.state.issues = [
    {
      sku: "001",
      field: "qty",
      value: 20,
      message: "timeout",
      attempts: 1,
      retryAt: 0,
    },
  ]
  f.native.stockVersion = "v2"
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [])
  assert.match(f.state.issues[0].message, /Inventory changed/)
})

test("a single edited field never replays held writes", async () => {
  const f = fixture()
  await f.push()
  f.grid()[1] = ["001", 234, 11]
  f.state.issues = ["price", "qty"].map((field, i) => ({
    sku: "001",
    field,
    value: [234, 11][i],
    attempts: 2,
    message:
      "Store write failed. Check the worker logs and verify the store value.",
  }))
  await f.pull()
  assert.deepEqual(f.writes, [])
  f.grid()[1][2] = 12
  await f.pull()
  assert.deepEqual(f.writes, [["qty", 12]])
  assert.equal(f.state.issues.length, 1)
})
test("fresh edits run separately from due transient retries", async () => {
  const f = fixture()
  await f.push()
  f.grid()[1] = ["001", 234, 11]
  f.state.issues = [
    {
      sku: "001",
      field: "price",
      value: 234,
      attempts: 1,
      retryAt: 0,
      message: "Timed out.",
    },
  ]
  await f.pull()
  assert.deepEqual(f.writes, [["qty", 11]])
  await f.pull()
  assert.deepEqual(f.writes, [
    ["qty", 11],
    ["price", 234],
  ])
})
test("cleanup preserves notes, formulas, zero values and a concurrent edit in the backup", async () => {
  const {
    Workbook,
    WorkbookUnavailable,
  } = require("../.medusa/server/src/sync/google")
  const book = Object.create(Workbook.prototype)
  book.options = { sheetId: 5 }
  const rows = [
    {},
    { values: [{ note: "keep" }] },
    {},
    { values: [{ userEnteredValue: { numberValue: 4 } }] },
    { values: [{}, { userEnteredValue: { formulaValue: '=""' } }] },
    {},
    { values: [{}, { userEnteredValue: { numberValue: 0 } }] },
    {},
  ]
  let copy
  book.post = async (method, { requests }) => {
    assert.equal(method, "batchUpdate")
    copy = requests[0].duplicateSheet
    assert.deepEqual(
      requests
        .slice(1)
        .map((r) => r.deleteDimension.range)
        .map((r) => [r.startIndex, r.endIndex]),
      [
        [5, 6],
        [2, 4],
      ]
    )
  }
  book.outputTab = async (id) => {
    assert.equal(id, copy.newSheetId)
    rows[2] = { values: [{ note: "typed while syncing" }] }
    return {
      properties: { title: copy.newSheetName },
      data: [{ rowData: rows }],
    }
  }
  book.removeBackup = async () => assert.fail("must retain concurrent edits")
  await assert.rejects(book.removeEmptyRows(rows, 0), WorkbookUnavailable)
})
test("color rules follow mapped fields and preserve unrelated formatting when removed", () => {
  const {
    statusColorRequests,
  } = require("../.medusa/server/src/sync/status-colors")
  const merchant = {
    booleanRule: { condition: { values: [{ userEnteredValue: "=TRUE" }] } },
  }
  const configure = (enabled, current, status = 6) =>
    statusColorRequests(5, [1, 3, 4], status, enabled, current)
  assert.deepEqual(configure(false, [merchant]), [])
  const rules = configure(true, [merchant]).map(
    (req) => req.addConditionalFormatRule.rule
  )
  assert.deepEqual(
    rules.map((r) => r.ranges[0].startColumnIndex),
    [3, 3, 3, 4, 4, 4, 6, 6, 6]
  )
  const formula = (i) =>
    rules[i].booleanRule.condition.values[0].userEnteredValue
  assert.match(formula(2), /LEN\(\$D2\).*\$G2.*Price synced/)
  assert.match(formula(3), /LEN\(\$E2\).*\$G2.*Quantity failed/)
  assert.match(formula(6), /failed.*synced/)
  assert.deepEqual(configure(true, [...rules, merchant]), [])
  const remove = configure(false, [merchant, ...rules])
  assert.deepEqual(
    remove.map((r) => r.deleteConditionalFormatRule.index),
    [9, 8, 7, 6, 5, 4, 3, 2, 1]
  )
  assert.equal(configure(true, rules, 27).length, 18)
})

test("manual pull retries LOCOM5 once with fresh edits, notifications and scheduled polls leave it held", async () => {
  const f = fixture(),
    batches = []
  Object.assign(f.native, {
    sku: "LOCOM5",
    price: null,
    priceId: "",
    qty: 0,
    stockVersion: "old",
  })
  const other = {
    ...f.native,
    sku: "OTHER",
    variantId: "v2",
    price: 25,
    priceId: "p",
  }
  f.ops.catalog = async () => structuredClone([f.native, other])
  f.ops.batch = async (changes, steps) => {
    batches.push(changes)
    for (const step of Object.values(steps)) await step()
  }
  f.ops.apply = async (before, current, field, value) => {
    const target = current.sku === "OTHER" ? other : f.native
    if (field === "price") current.priceId = target.priceId = "created"
    target[field] = value
  }
  await f.push()
  f.grid()[1] = ["LOCOM5", 9800, 2]
  f.state.issues = ["price", "qty"].map((field, i) => ({
    sku: "LOCOM5",
    field,
    value: [9800, 2][i],
    attempts: 3,
    message:
      "Store update could not be verified. Check the worker logs and verify the store value.",
  }))
  await f.pull()
  f.ops.scheduled = false
  await f.pull()
  assert.equal(batches.length, 0)
  f.grid()[2][2] = 6
  f.ops.manualPull = true
  await f.pull()
  await f.pull()
  assert.equal(batches.length, 1)
  assert.deepEqual(
    batches[0].map((x) => [x.sku, x.field, x.value]),
    [
      ["LOCOM5", "price", 9800],
      ["LOCOM5", "qty", 2],
      ["OTHER", "qty", 6],
    ]
  )
  assert.deepEqual(f.state.issues, [])
  assert.equal(f.native.price, 9800)
  assert.equal(f.native.qty, 2)
})
test("manual retry keeps changed stock, deleted prices and conflicts protected", async () => {
  const f = fixture()
  f.native.stockVersion = "v1"
  await f.push()
  f.grid()[1] = ["001", 150, 12]
  f.state.issues = ["price", "qty"].map((field, i) => ({
    sku: "001",
    field,
    value: [150, 12][i],
    message:
      "Store update could not be verified. Check the worker logs and verify the store value.",
  }))
  f.ops.manualPull = true
  f.native.price = null
  f.native.priceId = ""
  f.native.stockVersion = "v2"
  await f.pull()
  await f.pull()
  assert.deepEqual(f.writes, [])
  assert.equal(f.state.issues.length, 2)
})
