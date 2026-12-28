<script lang="ts">
  import { invoke } from "@tauri-apps/api/core";
  import SharePointCheck from "./SharePointCheck.svelte";
  import Workspace from "./Workspace.svelte";
  import type { Startup } from "./types";
  import "./theme.css";
  const initial = invoke<Startup>("startup");
</script>
{#await initial}
  <p class="loading">Đang mở Report Tools…</p>
{:then state}
  {#if state.check}
    <SharePointCheck version={state.version} urls={[state.settings.sp_wl_url,state.settings.sp_rw_url,state.settings.sp_dist_url]} signedIn={!!state.host}/>
  {:else}
    <Workspace initial={state}/>
  {/if}
{:catch e}
  <p class="loading">{String(e)}</p>
{/await}
