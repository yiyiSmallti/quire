// What an engine reads from a document when asked nothing new: the text
// office_read gives, and the model the editor gets. Run with the engine of
// the last release, it writes the baseline the engine run compares with:
// node golden.mjs LIB FILE DIR
import fs from 'node:fs'
import path from 'node:path'
import { plainModel } from '../harness.mjs'
const [lib, file, dir] = process.argv.slice(2)
const { readDocx, docxUiModel } = await import(path.join(lib, 'docx.js'))

const buf = fs.readFileSync(file)
const name = path.basename(file).replace(/\.docx$/, '')
fs.mkdirSync(dir, { recursive: true })
fs.writeFileSync(path.join(dir, `${name}-read.txt`), readDocx(buf))
fs.writeFileSync(path.join(dir, `${name}-model.json`), plainModel(docxUiModel(buf)))
