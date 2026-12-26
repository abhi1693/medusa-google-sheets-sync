const assert = require("node:assert/strict")
const { test } = require("node:test")
const { settingsRequest } = require("../.medusa/server/src/sync/settings-http")
const { parseAccount, runtime } = require("../.medusa/server/src/sync/settings")
for (const action of ["read", "save", "verify", "columns"]) {
  test(
    "the settings " +
      action +
      " endpoint checks the native staff actor and its specific permission",
    async () => {
      let checked = []
      const scope = {
        resolve() {
          return {
            config: {
              authorize: async (_req, permission) => {
                checked.push(permission)
                return false
              },
            },
          }
        },
      }
      const res = {
        setHeader() {},
        sendStatus(status) {
          return status
        },
      }
      assert.equal(
        await settingsRequest(
          {
            scope,
            auth_context: { actor_type: "customer", actor_id: "customer" },
          },
          res,
          action
        ),
        403
      )
      assert.deepEqual(checked, [])
      assert.equal(
        await settingsRequest(
          { scope, auth_context: { actor_type: "user", actor_id: "staff" } },
          res,
          action
        ),
        403
      )
      assert.deepEqual(checked, [
        action === "read" ? "settings.view" : "settings.manage",
      ])
    }
  )
}
test("uploaded credentials accept only Google service-account RSA keys", () => {
  for (const value of [
    "",
    "{}",
    JSON.stringify({ type: "external_account", client_email: "a@example.com" }),
    JSON.stringify({
      type: "service_account",
      client_email: "a@example.com",
      private_key: "invalid",
    }),
  ]) {
    assert.throws(() => parseAccount(value), /valid Google service-account/)
  }
})

test("a missing service account or rejected key cannot verify editor access", async (t) => {
  const { GoogleAuth, JWT } = require("google-auth-library")
  const {
    Workbook,
    WorkbookUnavailable,
  } = require("../.medusa/server/src/sync/google")
  const book = new Workbook(
    {
      spreadsheetId: "test",
      sheetId: 0,
      headers: ["SKU", "Price", "Qty"],
    },
    { client_email: "fixture@example.test", private_key: "fixture" }
  )
  for (const [description, message] of [
    [
      "Invalid grant: account not found",
      /could not find the configured service account/,
    ],
    ["Invalid JWT Signature.", /rejected the service account credentials/],
  ]) {
    const request = t.mock.method(GoogleAuth.prototype, "request", async () => {
      throw {
        response: {
          status: 400,
          data: { error: "invalid_grant", error_description: description },
        },
      }
    })
    await assert.rejects(
      book.verifyAccess(),
      (e) => e instanceof WorkbookUnavailable && message.test(e.message)
    )
    assert.equal(request.mock.callCount(), 1)
    const client = await request.mock.calls[0].this.getClient()
    assert.ok(client instanceof JWT)
    assert.equal(client.email, "fixture@example.test")
    assert.equal(client.key, "fixture")
    assert.deepEqual(client.scopes, [
      "https://www.googleapis.com/auth/spreadsheets",
      "https://www.googleapis.com/auth/drive.metadata.readonly",
    ])
    request.mock.restore()
  }
})

test("only saved Admin data can supply a workbook, location or signing secret", async () => {
  const service = {
    config: {
      spreadsheetId: "old",
      sheetId: 42,
      locationId: "old",
      webhookSecret: "old",
    },
    listSheetSyncConfigurations: async () => [],
  }
  const { config, credentials } = await runtime({ resolve: () => service })
  assert.equal(config.spreadsheetId, "")
  assert.equal(config.sheetId, 0)
  assert.equal(config.locationId, "")
  assert.equal(config.webhookSecret, "")
  assert.equal(credentials, undefined)
})
