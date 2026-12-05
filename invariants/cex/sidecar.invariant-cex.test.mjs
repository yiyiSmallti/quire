// QL-7 反例：宿主正常停止（SIGTERM）恰好落在 preview.register 等待回答期间时，
// 边车以退出码 1 结束并打印 "Host channel closed"，看起来像一次失败。
// 期望：正常停止以 0 退出。TLC 在 proofs/quire/Sidecar.tla 的 StopIsClean 上给出同一路径。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { startPeer } from '../lib/peer.mjs'

test('QL-7 注册进行中收到 SIGTERM 仍以 0 退出', async () => {
  const p = startPeer('sidecar.mjs')
  try {
    p.send({ id: 1, method: 'hello', params: { protocol: 1 } })
    await p.wait((j) => j.method === 'preview.register')
    p.child.kill('SIGTERM')
    const ex = await p.exitWithin(3000)
    assert.ok(ex, '没有退出')
    assert.equal(ex.code, 0, `退出码 ${ex.code}，stderr: ${p.stderr().trim()}`)
  } finally { p.kill() }
})
