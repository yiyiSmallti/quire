// Stand-in for Alcove's bridge (@precinct/alcove-bridge) in quire's
// end-to-end runs. Like the bridge it provides the alcoveHost service only
// when there is a host to reach, a moment after it loaded, and each call
// resolves to { ok: true } or { ok: false, reason }. The contract is the
// bridge's (precinct-alcove, bridge/lib/index.js, hostService).
//
// QUIRE_E2E_HOST_LOG names a file: each call is appended to it as a JSON
// line, and while <that file>.refuse exists openPane is refused with the
// reason written in it. Without the variable there is no host, as for the
// bridge outside Alcove.
import fs from 'node:fs'

export const name = 'quire-e2e-alcove'

export function apply (ctx) {
  const log = process.env.QUIRE_E2E_HOST_LOG
  if (!log) return
  const withSync = process.env.QUIRE_E2E_HOST_SYNC === '1'
  const answer = (method, args) => {
    fs.appendFileSync(log, JSON.stringify({ method, args }) + '\n')
    if (method === 'openPane' && fs.existsSync(log + '.refuse')) return { ok: false, reason: fs.readFileSync(log + '.refuse', 'utf8').trim() }
    if (method === 'syncPins' && fs.existsSync(log + '.refuse-sync')) return { ok: false, reason: fs.readFileSync(log + '.refuse-sync', 'utf8').trim() || 'sync refused' }
    return { ok: true }
  }
  const timer = setTimeout(() => ctx.provide('alcoveHost', {
    openPane: async (args) => answer('openPane', args),
    openFile: async (args) => answer('openFile', args),
    registerPreview: async (args) => answer('registerPreview', args),
    ...(withSync
      ? {
          syncPins: async (args) => answer('syncPins', args),
          onClearPins: () => () => {}
        }
      : {})
  }), 50)
  ctx.on('dispose', () => clearTimeout(timer))
}
