const fs = require("node:fs")
const os = require("node:os")
const path = require("node:path")
const { randomBytes } = require("node:crypto")
const { execFileSync, spawnSync } = require("node:child_process")
const { Client } = require("pg")

async function run() {
  const url = new URL(process.env.DATABASE_URL)
  if (
    process.env.CI !== "true" ||
    process.env.NODE_ENV !== "test" ||
    url.hostname !== "db" ||
    url.username !== "sheets_test" ||
    url.pathname !== "/sheets_test"
  )
    throw Error("Requires the disposable plugin CI database.")
  const db = new Client({ connectionString: url.href })
  const name = "sheets_test_" + randomBytes(8).toString("hex")
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "sheet-plugin-"))
  const plugin = path.resolve(__dirname, "../..")
  await db.connect()
  await db.query('CREATE DATABASE "' + name + '"')
  try {
    const modules = path.join(root, "node_modules")
    fs.mkdirSync(modules)
    for (const dep of fs.readdirSync(path.join(plugin, "node_modules"))) {
      if (dep !== "@abhi1693")
        fs.symlinkSync(
          path.join(plugin, "node_modules", dep),
          path.join(modules, dep)
        )
    }
    fs.mkdirSync(path.join(modules, "@abhi1693"))
    const installed = path.join(
      modules,
      "@abhi1693",
      "medusa-google-sheets-sync"
    )
    fs.mkdirSync(installed)
    const packed = execFileSync(
      "npm",
      ["pack", "--ignore-scripts", "--silent", "--pack-destination", root],
      {
        cwd: plugin,
        encoding: "utf8",
      }
    ).trim()
    execFileSync("tar", [
      "-xzf",
      path.join(root, packed),
      "--strip-components=1",
      "-C",
      installed,
    ])
    fs.mkdirSync(path.join(root, "src"))
    fs.writeFileSync(path.join(root, "src", "index.ts"), "export {}\n")
    for (const file of ["medusa-config.js", "verify.js"])
      fs.copyFileSync(path.join(__dirname, file), path.join(root, file))
    fs.writeFileSync(
      path.join(root, "package.json"),
      '{"name":"sheets-ci","version":"1.0.0","dependencies":{"@medusajs/medusa":"2.22.4"}}'
    )
    fs.copyFileSync(
      path.join(plugin, "tsconfig.json"),
      path.join(root, "tsconfig.json")
    )
    url.pathname = "/" + name
    for (const args of [["build"], ["db:migrate"], ["exec", "./verify.js"]]) {
      const result = spawnSync(
        process.execPath,
        [require.resolve("@medusajs/cli/cli.js"), ...args],
        {
          cwd: root,
          env: { ...process.env, DATABASE_URL: url.href },
          stdio: "inherit",
        }
      )
      if (result.status !== 0)
        throw Error("Medusa " + args.join(" ") + " failed")
    }
  } finally {
    await db.query('DROP DATABASE "' + name + '" WITH (FORCE)')
    await db.end()
    fs.rmSync(root, { recursive: true, force: true })
  }
}
run().catch((error) => {
  console.error(error)
  process.exitCode = 1
})
