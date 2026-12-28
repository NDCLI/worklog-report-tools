<script lang="ts">
  import {onMount} from "svelte";
  let {save,close}:{save:(s:boolean[])=>void,close:()=>void}=$props();
  const sheets=["Task","Annotator","Inspector","Xep_Hang","Audit_&_Notes"];
  let selected=$state(sheets.map(()=>true));
  let dialog:HTMLDialogElement;
  onMount(()=>dialog.showModal());
</script>
<dialog bind:this={dialog} onclose={close}>
  <h2>Xuất Excel (.xlsx)</h2>
  <p>Chọn các sheet cho báo cáo đang xem.</p>
  {#each sheets as s,i}<label class="export-check"><input type="checkbox" bind:checked={selected[i]}/>{s}</label>{/each}
  <div class="row end"><button onclick={close}>Hủy</button><button class="primary" disabled={!selected.some(Boolean)} onclick={()=>save([...selected])}>Chọn nơi lưu</button></div>
</dialog>
