<script lang="ts">
  import { invoke } from "@tauri-apps/api/core";
  import SharePointCheck from "./SharePointCheck.svelte";
  const initial = invoke<{settings:Record<string,string>,host:string|null,check:boolean}>("startup");
</script>
{#await initial then state}
  {#if state.check}
    <SharePointCheck urls={[state.settings.sp_wl_url,state.settings.sp_rw_url,state.settings.sp_dist_url]} signedIn={!!state.host}/>
  {:else}
    <main><h1>Annotator &amp; Inspector Report</h1></main>
  {/if}
{:catch e}<p>{String(e)}</p>{/await>
