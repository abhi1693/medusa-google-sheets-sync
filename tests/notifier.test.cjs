const test = require("node:test")
const assert = require("node:assert/strict")
const { readFileSync } = require("node:fs")
const { runInNewContext } = require("node:vm")
const { createHmac, randomUUID } = require("node:crypto")
const { verifyNotification } = require("../.medusa/server/src/sync/notify")

test("the installer identifies invalid properties without disclosing their values", () => {
  const properties = {
    SPREADSHEET_ID: "file",
    SHEET_ID: "0",
    NOTIFY_URL: "https://store.example.test/hooks/google-sheets-sync",
    WEBHOOK_SECRET: "a".repeat(32),
  }
  const script = {
    PropertiesService: {
      getScriptProperties: () => ({ getProperties: () => properties }),
    },
    ScriptApp: {
      getProjectTriggers: () => [
        {
          getHandlerFunction: () => "notifyStoreOfEdit",
          getTriggerSourceId: () => "file",
        },
      ],
    },
  }
  runInNewContext(
    readFileSync(require.resolve("../google/notify.gs"), "utf8"),
    script
  )
  script.installGoogleSheetsSync()
  for (const [key, invalid] of Object.entries({
    SPREADSHEET_ID: "https://docs.google.com/spreadsheets/d/file/edit",
    SHEET_ID: "gid=0",
    NOTIFY_URL: "http://private-host.invalid",
    WEBHOOK_SECRET: "short-private-value",
  })) {
    const valid = properties[key]
    for (const value of [invalid, ""]) {
      properties[key] = value
      assert.throws(
        () => script.installGoogleSheetsSync(),
        (error) => {
          assert.match(error.message, new RegExp(`^${key} `, "m"))
          assert.ok(!error.message.includes(invalid))
          assert.equal(error.message.split("\n").length, 2)
          return true
        }
      )
    }
    properties[key] = valid
  }
})

test("the shipped Google trigger signs a bulk paste and ignores unrelated tabs and columns", () => {
  const properties = {
    SPREADSHEET_ID: "file",
    SHEET_ID: "0",
    NOTIFY_URL: "https://store.example.test/hooks/google-sheets-sync",
    WEBHOOK_SECRET: "a".repeat(32),
  }
  const requests = []
  const script = {
    PropertiesService: {
      getScriptProperties: () => ({ getProperties: () => properties }),
    },
    Utilities: {
      getUuid: randomUUID,
      Charset: { UTF_8: "UTF-8" },
      computeHmacSha256Signature: (payload, key) =>
        Array.from(createHmac("sha256", key).update(payload).digest(), (v) =>
          v > 127 ? v - 256 : v
        ),
    },
    UrlFetchApp: { fetch: (url, options) => requests.push({ url, options }) },
  }
  runInNewContext(
    readFileSync(require.resolve("../google/notify.gs"), "utf8"),
    script
  )
  const edit = (sheetId, column) => ({
    source: { getId: () => "file" },
    range: {
      getSheet: () => ({ getSheetId: () => sheetId }),
      getColumn: () => column,
    },
  })
  script.notifyStoreOfEdit(edit(5, 2))
  script.notifyStoreOfEdit(edit(0, 4))
  assert.equal(requests.length, 0)
  script.notifyStoreOfEdit(edit(0, 1))
  const { url, options } = requests[0],
    body = JSON.parse(options.payload)
  assert.equal(url, properties.NOTIFY_URL)
  assert.deepEqual(Object.keys(body).sort(), [
    "id",
    "sheetId",
    "spreadsheetId",
    "time",
  ])
  assert.equal(
    verifyNotification(
      {
        spreadsheetId: "file",
        sheetId: 0,
        webhookSecret: properties.WEBHOOK_SECRET,
      },
      body,
      options.headers["X-Sheet-Signature"]
    ),
    body.id
  )
})
