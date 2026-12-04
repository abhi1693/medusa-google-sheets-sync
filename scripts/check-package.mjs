import assert from "node:assert/strict"
import { execFileSync } from "node:child_process"
import { readFileSync, readdirSync } from "node:fs"
import { join } from "node:path"

const manifest = JSON.parse(readFileSync("package.json", "utf8"))
const lock = JSON.parse(readFileSync("package-lock.json", "utf8"))
const result = JSON.parse(
  execFileSync("npm", ["pack", "--ignore-scripts", "--dry-run", "--json"], {
    encoding: "utf8",
  })
)
const [archive] = Object.values(result)
assert.equal(archive.name, manifest.name)
assert.equal(archive.version, manifest.version)
assert.equal(lock.packages[""].version, manifest.version)
const files = new Set(archive.files.map((file) => file.path))
function sourceFiles(directory) {
  return readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
    const path = join(directory, entry.name)
    return entry.isDirectory() ? sourceFiles(path) : [path]
  })
}
const required = [
  "LICENSE",
  "README.md",
  manifest.main.slice(2),
  manifest.types.slice(2),
  manifest.exports["./admin"].import.slice(2),
  manifest.exports["./admin"].require.slice(2),
  ...manifest.config.release.requiredFiles,
]
for (const file of sourceFiles("src")) {
  required.push(file)
  if (file.endsWith(".ts") && !file.startsWith("src/admin/"))
    required.push(".medusa/server/" + file.replace(/\.ts$/, ".js"))
}
for (const match of readFileSync("README.md", "utf8").matchAll(
  /\]\(([^\s)#]+)(?:#[^)]*)?\)/g
)) {
  if (!match[1].includes(":")) required.push(match[1])
}
for (const file of required)
  assert.ok(files.has(file), "Missing from npm archive: " + file)
for (const file of files)
  assert.doesNotMatch(
    file,
    /(^|\/)(?:\.local|\.env(?:\.[^/]*)?|tests|node_modules|\.git)(\/|$)/
  )
console.log(
  "Verified",
  archive.filename,
  "with",
  files.size,
  "files including the server, Admin, migrations, Apps Script and README assets."
)
