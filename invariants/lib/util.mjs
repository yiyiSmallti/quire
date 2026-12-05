// 不变量测试的共用工具：定位插件源码、在子进程里带超时运行一段代码（用于可能死循环的输入）。
import { spawnSync } from 'node:child_process'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

export const LIB = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../../plugin/lib')
export const lib = (name) => path.join(LIB, name)
export const libUrl = (name) => new URL('file://' + lib(name)).href

// runIsolated 在新的 node 进程里执行 ESM 代码 src，最多等 ms 毫秒。
// 返回 { timedOut, status, stdout, stderr }。
export function runIsolated (src, ms = 3000, env = {}) {
  const r = spawnSync(process.execPath, ['--input-type=module', '-e', src], {
    timeout: ms, encoding: 'utf8', env: { ...process.env, ...env }, killSignal: 'SIGKILL'
  })
  return { timedOut: r.error?.code === 'ETIMEDOUT' || r.signal === 'SIGKILL', status: r.status, stdout: r.stdout, stderr: r.stderr }
}
