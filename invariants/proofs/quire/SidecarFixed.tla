------------------------- MODULE SidecarFixed -------------------------
(* 修复 C8（QL-7）之后的边车模型：与 Sidecar.tla 相同，只有 RejectPending 不同——
   catch 分支开头 `if (stopped) return`，正常停止时不再置 exitCode = 1。
   Sidecar.tla 保留修复前的模型，Sidecar_cex.cfg 在它上面复现原反例。
   quire 边车（plugin/lib/sidecar.mjs + rpc.mjs）的生命周期模型。
   每个 JS 的 await 点拆成一个原子动作；宿主可在任何时刻停止（SIGTERM 或 stdin 结束），
   也可回答 ok / 拒绝 / 不答（30 s 超时）。                                           *)
EXTENDS Naturals

VARIABLES
  started,      \* sidecar.mjs: started
  stopped,      \* sidecar.mjs: stopped
  pc,           \* setImmediate 里那个异步任务的位置
  preview,      \* 预览 HTTP 服务器 "none" | "open" | "closed"
  chan,         \* rpcPeer 的 closed 标志 "open" | "closed"
  pending,      \* preview.register 是否在等回答
  exitCode,     \* process.exitCode
  helloReplied, \* hello 的回答已写出
  registers,    \* 发出 preview.register 的次数
  hostFault     \* 宿主是否拒绝 / 超时过（这种情况下退出码 1 是应当的）

vars == <<started, stopped, pc, preview, chan, pending, exitCode, helloReplied, registers, hostFault>>

Init ==
  /\ started = FALSE /\ stopped = FALSE /\ pc = "idle" /\ preview = "none"
  /\ chan = "open" /\ pending = FALSE /\ exitCode = 0 /\ helloReplied = FALSE
  /\ registers = 0 /\ hostFault = FALSE

\* hello：rpcPeer 先 await handler（同步返回），回答在 setImmediate 之前写出。
Hello ==
  /\ chan = "open" /\ ~started
  /\ started' = TRUE /\ helloReplied' = TRUE /\ pc' = "sched"
  /\ UNCHANGED <<stopped, preview, chan, pending, exitCode, registers, hostFault>>

\* setImmediate 回调开头：if (stopped) return
RunImmediate ==
  /\ pc = "sched"
  /\ pc' = IF stopped THEN "done" ELSE "starting"
  /\ UNCHANGED <<started, stopped, preview, chan, pending, exitCode, helloReplied, registers, hostFault>>

\* await startPreview(...) 结束；随后 if (stopped) close；否则 host.call（通道已关则立即 reject）
PreviewReady ==
  /\ pc = "starting"
  /\ IF stopped
       THEN /\ preview' = "closed" /\ pc' = "done"
            /\ UNCHANGED <<chan, pending, exitCode, registers>>
       ELSE IF chan = "closed"
         THEN /\ preview' = "closed" /\ pc' = "failed" /\ exitCode' = 1
              /\ UNCHANGED <<chan, pending, registers>>
         ELSE /\ preview' = "open" /\ pending' = TRUE /\ pc' = "registering"
              /\ registers' = registers + 1
              /\ UNCHANGED <<chan, exitCode>>
  /\ UNCHANGED <<started, stopped, helloReplied, hostFault>>

HostOk ==
  /\ pending /\ chan = "open"
  /\ pending' = FALSE /\ pc' = "done"
  /\ UNCHANGED <<started, stopped, preview, chan, exitCode, helloReplied, registers, hostFault>>

\* 拒绝或超时：catch 分支 close 预览、exitCode = 1、关通道、毁 stdin
HostRefuseOrTimeout ==
  /\ pending /\ chan = "open"
  /\ pending' = FALSE /\ pc' = "failed" /\ preview' = "closed" /\ exitCode' = 1
  /\ chan' = "closed" /\ hostFault' = TRUE
  /\ UNCHANGED <<started, stopped, helloReplied, registers>>

\* stop()：stopped = true; preview?.close(); host.close(); stdin.destroy()
Stop ==
  /\ ~stopped
  /\ stopped' = TRUE /\ chan' = "closed"
  /\ preview' = IF preview = "open" THEN "closed" ELSE preview
  /\ UNCHANGED <<started, pc, pending, exitCode, helloReplied, registers, hostFault>>

\* host.close() 把等待中的调用 reject；catch 分支在下一个微任务里执行。
\* 修复后：catch 开头 if (stopped) return —— stop() 已经关了预览和通道。
RejectPending ==
  /\ pending /\ chan = "closed"
  /\ pending' = FALSE
  /\ IF stopped
       THEN /\ pc' = "done" /\ UNCHANGED <<preview, exitCode>>
       ELSE /\ pc' = "failed" /\ preview' = "closed" /\ exitCode' = 1
  /\ UNCHANGED <<started, stopped, chan, helloReplied, registers, hostFault>>

Next == Hello \/ RunImmediate \/ PreviewReady \/ HostOk \/ HostRefuseOrTimeout \/ Stop \/ RejectPending

Spec == Init /\ [][Next]_vars /\ WF_vars(RunImmediate) /\ WF_vars(PreviewReady) /\ WF_vars(RejectPending)

\* 进程会退出：没有打开的服务器、没有等待中的调用（计时器）、没有排队的任务、通道已关
Exited == chan = "closed" /\ preview # "open" /\ ~pending /\ pc \notin {"sched", "starting", "registering"}

TypeOK ==
  /\ pc \in {"idle", "sched", "starting", "registering", "done", "failed"}
  /\ preview \in {"none", "open", "closed"} /\ chan \in {"open", "closed"}
  /\ exitCode \in {0, 1} /\ registers \in 0..1

RegisterAfterHello == registers > 0 => helloReplied          \* QL-1
AtMostOneRegister  == registers <= 1                          \* QL-2
NoLeakAfterStop    == (stopped /\ pc \in {"idle", "done", "failed"}) => preview # "open"   \* QL-3/5/6
FailedIsClosed     == pc = "failed" => (preview # "open" /\ exitCode = 1)                 \* QL-4
StopIsClean        == (Exited /\ stopped /\ ~hostFault) => exitCode = 0                    \* QL-7（反例）

Inv == TypeOK /\ RegisterAfterHello /\ AtMostOneRegister /\ NoLeakAfterStop /\ FailedIsClosed

StopLeadsToExit == stopped ~> Exited                          \* 停止后必然退出
=============================================================================
