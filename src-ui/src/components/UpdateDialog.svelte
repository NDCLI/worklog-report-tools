<script lang="ts">
  import type {Update} from "../types";
  import {onMount} from "svelte";
  let {version,update,apply,close}:{version:string,update:Update,apply:()=>void,close:()=>void}=$props();
  let dialog:HTMLDialogElement;
  onMount(()=>dialog.showModal());
</script>
<dialog bind:this={dialog} onclose={close}>
  <h2>Cập nhật Report Tools</h2>
  <p>v{version} → v{update.version} · {(update.bytes/1e6).toFixed(1)} MB</p>
  <pre>{update.changelog||"Bản cập nhật mới."}</pre>
  <p>Ứng dụng sẽ kiểm tra SHA-256, thay tệp hiện tại và khởi động lại.</p>
  <div class="row end"><button onclick={close}>Để sau</button><button class="primary" onclick={apply}>Cập nhật ngay</button></div>
</dialog>
