# quire 证明与模型

## Sidecar.tla —— 边车生命周期（QL-1 … QL-7）

模型对象：`plugin/lib/sidecar.mjs` 与 `plugin/lib/rpc.mjs`。每个 `await` 点是一个原子动作；
宿主可在任意时刻停止（SIGTERM / SIGINT / stdin 结束都走 `stop()`），可回答 ok、拒绝或不答（30 s 超时与拒绝同一分支）。

运行（在本目录）：

```sh
java -XX:+UseParallelGC -cp /home/user/tools/tla2tools.jar tlc2.TLC -workers 4 -config Sidecar.cfg Sidecar.tla
java -XX:+UseParallelGC -cp /home/user/tools/tla2tools.jar tlc2.TLC -workers 4 -config Sidecar_cex.cfg Sidecar.tla
```

- `Sidecar.cfg`：`Inv`（TypeOK、RegisterAfterHello、AtMostOneRegister、NoLeakAfterStop、FailedIsClosed）与时序性质 `StopLeadsToExit`（弱公平）。
  结果：15 个状态全部穷举，无错误。终止状态是正常的，所以关了死锁检查。
- `Sidecar_cex.cfg`：`StopIsClean`（宿主没出错时，正常停止的退出码为 0）。
  结果：违反。轨迹为 Hello → RunImmediate → PreviewReady（preview.register 发出）→ Stop → RejectPending（exitCode = 1）。
  该轨迹已在真实代码上复现：`invariants/cex/sidecar.invariant-cex.test.mjs`（QL-7）。

模型对真实代码的抽象：只有一个宿主、一次 hello；`onClearPins` 不改变生命周期，未建模；Node 的“没有活动句柄就退出”抽象为谓词 `Exited`。
