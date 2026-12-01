<script lang="ts">
  import { getChatContext } from "@office-agents/core";
  import { runWriteSelfCheck } from "../write-self-check";
  const chat = getChatContext();
  const runtimeState = chat.state;
  let open = $state(false);
  let busy = $state(false);
  let attempted = $state(false);
  let status = $state("");
  let ok = $state(false);
  async function check() {
    if (busy || attempted || $runtimeState.isStreaming) return;
    busy = true;
    attempted = true;
    status = "正在创建测试页并独立读回文字……";
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      const result = await Promise.race([
        runWriteSelfCheck(chat.context),
        new Promise<never>((_resolve, reject) => {
          timer = setTimeout(() => reject(new Error("等待 PowerPoint 超时。写入状态未确定，请先查看是否已出现测试页，不要重复点击。")), 30000);
        }),
      ]);
      ok = true;
      status = `已在当前 PPT 第 ${result.position} 页写入并读回：${result.text}。请查看右侧测试页；测试后可手动删除。`;
    } catch (error) {
      status = `自检未通过：${error instanceof Error ? error.message : String(error)}`;
    } finally { if (timer) clearTimeout(timer); busy = false; }
  }
</script>

<div class="relative">
  <button type="button" class="px-2 py-1 text-xs" onclick={() => open = !open} aria-expanded={open}>写入自检</button>
  {#if open}
    <section class="fixed top-12 left-3 right-3 z-50 rounded-lg border p-4 shadow-lg" style="background:var(--chat-bg-primary, white); color:var(--chat-text-primary, black)">
      <p class="font-semibold">验证是否能实际操作当前 PPT</p>
      <p class="my-2 text-sm">通过 Agent 原有写入工具新增一张测试页，不修改原有页面，也不调用模型。测试后可手动删除该页。</p>
      <button type="button" class="rounded border px-3 py-2 text-sm disabled:opacity-50" disabled={busy || attempted || $runtimeState.isStreaming} onclick={check}>新建测试页并写入</button>
      <button type="button" class="ml-2 px-2 py-2 text-sm" onclick={() => open = false}>关闭</button>
      {#if status}<p role="status" class="mt-3 whitespace-pre-wrap break-words text-sm" style:color={ok ? "#16803c" : undefined}>{status}</p>{/if}
      {#if ok}<p class="mt-2 text-xs">仅证明基本写入与读回通道可用，不代表复杂图表任务已完成或文件已保存。</p>{/if}
    </section>
  {/if}
</div>
