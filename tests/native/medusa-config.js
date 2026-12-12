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
  modules: [
    {
      resolve: "@medusajs/medusa/locking",
      options: {
        providers: [
          {
            resolve: "@medusajs/medusa/locking-postgres",
            id: "invoice-postgres",
            is_default: false,
          },
          {
            resolve: "@medusajs/medusa/locking-redis",
            id: "commerce-redis",
            is_default: true,
            options: { redisUrl: "redis://redis:6379" },
          },
        ],
      },
    },
    {
      resolve: "@medusajs/medusa/workflow-engine-redis",
      options: { redis: { redisUrl: "redis://redis:6379" } },
    },
  ],
  plugins: [
    {
      resolve: "@abhi1693/medusa-google-sheets-sync",
      options: {
        lockProvider: "invoice-postgres",
        authorize: async () => true,
      },
    },
  ],
})
