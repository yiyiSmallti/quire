// A separately packaged MCP consumer of Quire’s copied Word engine.
import fs from 'node:fs'
import path from 'node:path'
import { readDocx, docxUiModel, editDocx, editDocxUi } from './engine/docx.js'
import { symbolChar } from './engine/symbol.js'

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

const tool = {
  name: 'engine_call',
  description: 'Call functions of the Word engine this plugin carries.',
  inputSchema: {
    type: 'object',
    properties: { dir: { type: 'string' }, calls: { type: 'array', items: { type: 'object' } } },
    required: ['dir', 'calls'],
    additionalProperties: false
  }
}
const methods = {
  initialize: ({ protocolVersion }) => ({
    protocolVersion, capabilities: { tools: {} },
    serverInfo: { name: 'quire-engine-consumer', version: '1.0.0' }
  }),
  'tools/list': () => ({ tools: [tool] }),
  async 'tools/call' ({ name, arguments: args }) {
    if (name !== tool.name) throw new Error('Unknown engine consumer tool')
    const results = []
    for (const call of args.calls) {
      try {
        results.push({ ok: await one(args.dir, call) })
      } catch (err) {
        results.push({ error: err.message })
      }
    }
    return { content: [{ type: 'text', text: JSON.stringify({ results }) }] }
  }
}
async function receive (line) {
  const req = JSON.parse(line)
  if (req.id == null) return
  const frame = { jsonrpc: '2.0', id: req.id }
  try {
    if (!methods[req.method]) throw new Error('Unknown MCP method')
    frame.result = await methods[req.method](req.params)
  } catch (err) {
    frame.error = { code: -32603, message: err.message }
  }
  process.stdout.write(JSON.stringify(frame).replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029') + '\n')
}

let buffer = ''
process.stdin.setEncoding('utf8')
for await (const chunk of process.stdin) {
  buffer += chunk
  let end
  while ((end = buffer.indexOf('\n')) >= 0) {
    const line = buffer.slice(0, end)
    buffer = buffer.slice(end + 1)
    if (line.trim()) await receive(line)
  }
}
