// The engine probe: a dsh plugin that is not quire but carries a copy of
// quire's Word engine (lib/engine/, put there when the end-to-end run packs
// this package) and calls its functions on files in the workspace, as a
// plugin built on the engine does. One tool, engine_call, runs a list of
// calls and reports each: what it did, or the error it threw.
import fs from 'node:fs'
import path from 'node:path'
import { readDocx, docxUiModel, editDocx, editDocxUi } from './engine/docx.js'
import { symbolChar } from './engine/symbol.js'

export const name = 'quire-engine-probe'
export const inject = ['tools']

const ANY = { type: 'object', additionalProperties: true }

async function one (dir, c) {
  const at = (p) => path.resolve(dir, String(p))
  const io = { loadImage: async (src) => fs.readFileSync(at(src)) }
  switch (c.fn) {
    case 'readDocx': {
      const text = readDocx(fs.readFileSync(at(c.file)), c.opts)
      fs.writeFileSync(at(c.dump), text)
      return `read ${text.length} characters`
    }
    case 'docxUiModel': {
      const model = c.opts ? docxUiModel(fs.readFileSync(at(c.file)), c.opts) : docxUiModel(fs.readFileSync(at(c.file)))
      fs.writeFileSync(at(c.dump), JSON.stringify(model))
      return `model of ${model.blocks.length} blocks`
    }
    case 'editDocx': case 'editDocxUi': {
      const { buffer, summary } = await (c.fn === 'editDocx' ? editDocx : editDocxUi)(fs.readFileSync(at(c.file)), c.ops, io)
      fs.writeFileSync(at(c.save ?? c.file), buffer)
      return summary
    }
    case 'symbolChar':
      return c.codes.map(([font, code]) => symbolChar(font, code) ?? '').join('|')
  }
  throw new Error(`engine_call: no function ${c.fn}`)
}

export function apply (ctx) {
  ctx.effect(() => ctx.tools.register({
    name: 'engine_call',
    description: 'Call functions of the Word engine this plugin carries.',
    parameters: {
      type: 'object',
      properties: { dir: { type: 'string' }, calls: { type: 'array', items: ANY } },
      required: ['dir', 'calls'],
      additionalProperties: false
    },
    output: { schema: ANY, render: (_args, value) => [{ type: 'text', text: JSON.stringify(value) }] },
    async execute (args) {
      const results = []
      for (const c of args.calls) {
        try {
          results.push({ ok: await one(args.dir, c) })
        } catch (err) {
          results.push({ error: err?.message ?? String(err) })
        }
      }
      return { results }
    }
  }))
}
