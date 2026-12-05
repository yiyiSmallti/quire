// 边车生命周期（plugin/lib/sidecar.mjs）。对应 TLA+ 模型 proofs/quire/Sidecar.tla。
// QL-1 preview.register 只在 hello 的回答发出之后才发出。
// QL-2 协议号不是 1 或第二次 hello 都被 -32602 拒绝，且不触发第二次注册。
// QL-3 注册完成后 stdin 结束，进程在 3 秒内以 0 退出（预览服务器不悬挂）。
// QL-4 宿主拒绝注册时进程以 1 退出（Alcove 将其计为崩溃并退避重启）。
// QL-5 hello 之前 stdin 就结束：进程退出，且从不发出 preview.register。
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { startPeer } from '../lib/peer.mjs'

const hello = (id, protocol = 1) => ({ id, method: 'hello', params: { protocol, alcoveVersion: '0.2.0', grantedCaps: [] } })

test('QL-1/QL-2/QL-3 握手顺序、拒绝重复 hello、正常停止', async () => {
  const p = startPeer('sidecar.mjs')
  try {
    p.send(hello(1, 2))
    const bad = await p.wait((j) => j.id === 1)
    assert.equal(bad.json.error?.code, -32602)
    p.send(hello(2))
    const ok = await p.wait((j) => j.id === 2)
    assert.ok(ok.json.result?.name)
    const reg = await p.wait((j) => j.method === 'preview.register')
    assert.ok(ok.at < reg.at, 'preview.register 早于 hello 回答')
    p.send(hello(3))
    const again = await p.wait((j) => j.id === 3)
    assert.equal(again.json.error?.code, -32602)
    p.send({ id: reg.json.id, result: { ok: true } })
    await new Promise((r) => setTimeout(r, 200))
    assert.equal(p.frames.filter((f) => f.json.method === 'preview.register').length, 1)
    p.child.stdin.end()
    const ex = await p.exitWithin(3000)
    assert.ok(ex, '停止后 3 秒内没有退出')
    assert.equal(ex.code, 0)
  } finally { p.kill() }
})

test('QL-4 宿主拒绝注册时以 1 退出', async () => {
  const p = startPeer('sidecar.mjs')
  try {
    p.send(hello(1))
    const reg = await p.wait((j) => j.method === 'preview.register')
    p.send({ id: reg.json.id, result: { ok: false, reason: 'nope' } })
    const ex = await p.exitWithin(3000)
    assert.ok(ex); assert.equal(ex.code, 1)
    assert.match(p.stderr(), /refused: nope/)
  } finally { p.kill() }
})

test('QL-5 hello 之前就结束 stdin', async () => {
  const p = startPeer('sidecar.mjs')
  try {
    p.child.stdin.end()
    const ex = await p.exitWithin(3000)
    assert.ok(ex); assert.equal(ex.code, 0)
    assert.ok(!p.frames.some((f) => f.json.method === 'preview.register'))
  } finally { p.kill() }
})

test('QL-6 hello 与 stdin 结束同一批到达：不注册，不悬挂', async () => {
  const p = startPeer('sidecar.mjs')
  try {
    p.child.stdin.end(JSON.stringify({ jsonrpc: '2.0', ...hello(1) }) + '\n')
    const ex = await p.exitWithin(3000)
    assert.ok(ex, '没有退出：预览服务器悬挂')
    assert.ok(!p.frames.some((f) => f.json.method === 'preview.register'))
  } finally { p.kill() }
})
