<script lang="ts">
  import type {Update} from "../types";
  let {update,open,close}:{update:Update,open:()=>void,close:()=>void}=$props();
</script>
<div class="notice row">Đã có phiên bản v{update.version}
  <button class="link" onclick={open}>Xem thay đổi</button><div class="spacer"></div>
  <button class="link" aria-label="Ẩn thông báo" onclick={close}>×</button>
</div>
