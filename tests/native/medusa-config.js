const { defineConfig } = require("@medusajs/framework/utils")
const url = new URL(process.env.DATABASE_URL)
if (
  process.env.CI !== "true" ||
  url.hostname !== "db" ||
  !/^\/sheets_test_[0-9a-f]+$/.test(url.pathname)
)
  throw Error("Disposable CI only")
module.exports = defineConfig({
  projectConfig: {
    databaseUrl: url.href,
    databaseDriverOptions: { connection: { ssl: false } },
    http: {
      jwtSecret: "local-only-sheets-ci-jwt-secret-012345",
      cookieSecret: "local-only-sheets-ci-cookie-secret-012345",
      storeCors: "",
      adminCors: "",
      authCors: "",
    },
  },
  plugins: [
    {
      resolve: "@abhi1693/medusa-google-sheets-sync",
      options: {
        spreadsheetId: "workbook",
        sheetId: 0,
        locationId: "sloc_sheet_warehouse",
        currencyCode: "inr",
        webhookSecret: "local-only-notification-secret-012345",
        authorize: async () => true,
      },
    },
  ],
})
