<script lang="ts">
  import Icon from './Icon.svelte';
  let {version,workspace,busy,ready,dark,action}:{version:string,workspace:boolean,busy:boolean,ready:boolean,dark:boolean,action:(name:string)=>void}=$props();
</script>
<header class="topbar">
  <div class="brand"><span class="mark"><Icon name="chart" size={21}/></span>
    <strong>Report Tools</strong><button class="version" title="Kiểm tra cập nhật" onclick={()=>action("version")}>v{version}</button>
  </div>
  {#if workspace}
    <button disabled={busy} onclick={()=>action("home")}>← Đổi nguồn</button>
    <button disabled={busy} onclick={()=>action("drive")}><Icon name="cloud"/>Nguồn OneDrive</button>
    <button disabled={busy} onclick={()=>action("sp")}>SharePoint</button>
    <button disabled={busy} onclick={()=>action("reload")}><Icon name="refresh"/>Nạp lại (F5)</button>
  {/if}
  <div class="spacer"></div>
  <button title={dark?"Chế độ sáng":"Chế độ tối"} onclick={()=>action("theme")}><Icon name={dark?"sun":"moon"}/>{dark?"Sáng":"Tối"}</button>
  {#if workspace}
    <button disabled={!ready} title="Ctrl+C" onclick={()=>action("copy")}><Icon name="copy"/>Copy bảng</button>
    <button disabled={!ready} class="primary" title="Ctrl+E" onclick={()=>action("export")}><Icon name="download"/>Xuất Excel (.xlsx)</button>
  {/if}
</header>
