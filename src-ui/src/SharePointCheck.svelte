<script lang="ts">
  import { invoke } from "@tauri-apps/api/core";
  import { listen } from "@tauri-apps/api/event";
  import { onMount } from "svelte";

  let { version, urls, signedIn }: { version:string, urls: string[], signedIn: boolean } = $props();
  let status = $state("Đang kiểm tra phiên đăng nhập…");
  let busy = $state(false);
  let done = $state(false);
  async function start(login: boolean) {
    busy = true;
    try {
      if (login) {
        status = "Hoàn tất đăng nhập và xác thực trong cửa sổ Microsoft.";
        await invoke("open_sp_login", {url: urls.find(Boolean)});
      } else {
        status = "Đang đồng bộ Work Log, Review và Distribution…";
        const paths = await invoke<string[]>("sync_sharepoint", {urls, forceDownload: false});
        status = "Đang kiểm tra lại phiên bản đã lưu…";
        await invoke("sync_sharepoint", {urls, forceDownload: false});
        status = "Đang đọc các tệp vừa đồng bộ…";
        const info = await invoke<{tasks:string[], warnings:string[]}>("load_dataset", {paths});
        if (!info.tasks.length || info.warnings.length) throw new Error("Chưa đọc đủ dữ liệu từ các tệp đã tải.");
        done = true;
        status = "Đã đăng nhập, đồng bộ và đọc dữ liệu thành công.";
      }
    } catch (e) { status = String(e); }
    finally { busy = false; }
  }
  onMount(() => {
    const events = Promise.all([
      listen("sp-login-success", () => start(false)),
      listen<string>("sp-login-error", e => { status = e.payload; })
    ]);
    events.then(() => start(!signedIn));
    return () => { events.then(list => list.forEach(f => f())); };
  });
</script>

<main>
  <section>
    <div>REPORT TOOLS &nbsp; / &nbsp; {version}</div>
    <h1>Kiểm tra SharePoint</h1>
    <p aria-live="polite">{status}</p>
    {#if busy}<progress></progress>
    {:else if !done}<button onclick={() => start(true)}>Đăng nhập lại</button>
    {:else}<strong>✓ Hoàn tất</strong>{/if}
  </section>
</main>
<style>
  main{font:15px 'Segoe UI',sans-serif;display:grid;place-items:center;min-height:100vh;background:#f2f6fc;color:#0f233e}
  section{width:480px;padding:44px;border:1px solid #dde6f3;border-radius:18px;background:white;box-shadow:0 12px 45px #2848790d}
  div{color:#2563eb;letter-spacing:1px;font-size:12px;font-weight:700}
  p{color:#435776;line-height:1.6;margin-bottom:28px}
  button{font:inherit;padding:10px 16px;color:white;background:#2563eb;border:none;border-radius:8px;cursor:pointer}
  progress{width:100%}
  strong{color:#087556}
</style>
