// Quire end-to-end failure modes covered by this entry:
//
// - npm omits the MCP/sidecar entry points, skill files or browser assets,
//   or their packed Alcove declarations cannot start on real Index.
// - The model loses an Office tool, its schema, its result/error, or the
//   installed skill. Creates/edits corrupt Office content or formatting.
// - An independent consumer cannot run the copied Word engine, or its
//   XML, native-reader output, references and formatting regress.
// - Word/Excel/PowerPoint previews fail to register or mount, overflow,
//   lose controls or artwork, or fail to save, undo, print or create files.
// - An incorrect token, origin, workspace ID, traversal or symlink exposes
//   files. A read-only model, direct MCP or HTTP caller can write a file.
// - A missing/refusing host is reported as success, a restart keeps an old
//   registration, or a stopped sidecar leaves the browser without feedback.
// - Annotations lose screenshots or stale-ref warnings, cross workspaces,
//   fail to retry on refusal, or survive host acknowledgement incorrectly.
//
// node e2e/run.mjs [vanilla] [web] [alcove] [engine]   (default: all)
// QUIRE_E2E_INDEX_BIN is required. Set ALCOVE_RUNTIME_MODULES when Index's
// pi-ai is not installed beside Node. Web/alcove also need Chrome or Edge
// (QUIRE_E2E_CHROME). QUIRE_E2E_NODE overrides Node for JS subprocesses.
// Every suite uses local, disposable model/workspace/host fixtures.
import { Report } from './harness.mjs'
import { indexBin } from './index-runtime.mjs'
import { vanilla } from './vanilla.mjs'
import { web } from './web.mjs'
import { alcove } from './alcove.mjs'
import { engine } from './engine.mjs'

const suites = { vanilla, web, alcove, engine }
const pick = process.argv.slice(2)
for (const name of pick) {
  if (!suites[name]) {
    console.error(`unknown suite ${name}; have: ${Object.keys(suites).join(', ')}`)
    process.exit(2)
  }
}
try { indexBin() } catch (err) {
  console.error(err.message)
  process.exit(2)
}
const rep = new Report()
for (const [name, fn] of Object.entries(suites)) {
  if (pick.length && !pick.includes(name)) continue
  try {
    await fn(rep)
  } catch (err) {
    rep.section(name).step('运行到底', err)
  }
}
const full = Object.keys(suites).every((name) => !pick.length || pick.includes(name))
const report = full ? 'quire-e2e.md' : 'quire-e2e-' + [...new Set(pick)].sort().join('-') + '.md'
rep.write(report)
const total = rep.sections.reduce((n, s) => n + s.lines.length, 0)
console.log(`\n${total} steps, ${rep.fails} failed; report: e2e/report/${report}`)
process.exitCode = rep.fails ? 1 : 0
