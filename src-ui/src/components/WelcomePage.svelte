<script lang="ts">
  import FileDropCard from "./FileDropCard.svelte";
  import Icon from "./Icon.svelte";
  let {links=$bindable(),paths=$bindable(),host,hover,busy,action,pick}:
    {links:string[],paths:string[],host:string|null,hover:number,busy:boolean,action:(name:string)=>void,pick:(i:number)=>void}=$props();
  const labels=["Work Log","Inspection & Rework","Distribution Sheet"];
</script>
<main class="welcome">
  <div class="welcome-body">
    <div class="intro"><small>ANNOTATOR & INSPECTOR REPORT</small><h1>Nguồn dữ liệu</h1></div>
    <section class="surface">
      <div class="row"><h2><Icon name="cloud" size={20}/>SharePoint</h2><div class="spacer"></div>
        <span class="connection" class:connected={!!host}>{host||"Chưa đăng nhập"}</span>
        <button disabled={busy} onclick={()=>action(host?"logout":"login")}>{host?"Đăng xuất":"Đăng nhập"}</button>
      </div>
      {#each labels as label,i}
        <label class="url">{label}<input type="url" placeholder="https://…sharepoint.com/" bind:value={links[i]} /></label>
      {/each}
      <div class="row end"><button class="primary" disabled={busy||!(links[0]||links[1])} onclick={()=>action("sync")}><Icon name="refresh"/>Đồng bộ SharePoint</button></div>
    </section>
    <section class="surface">
      <div class="row"><h2><Icon name="folder" size={20}/>Tệp Excel</h2><div class="spacer"></div>
        <button disabled={busy} onclick={()=>action("drive")}><Icon name="cloud"/>Tìm trên OneDrive</button>
      </div>
      <div class="cards">
        {#each labels as label,i}
          <FileDropCard index={i} {label} path={paths[i]} active={hover===i} pick={()=>pick(i)} clear={()=>paths[i]=""}/>
        {/each}
      </div>
      <div class="row end"><button class="primary" disabled={busy||!(paths[0]||paths[1])} onclick={()=>action("open")}>Mở báo cáo →</button></div>
    </section>
  </div>
</main>
