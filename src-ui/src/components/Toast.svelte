<script lang="ts">
  let {message,error}:{message:string,error:boolean}=$props();
</script>
{#if message}<div class="toast" class:error role="status">{message}</div>{/if}
