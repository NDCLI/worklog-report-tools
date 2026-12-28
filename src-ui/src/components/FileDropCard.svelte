<script lang="ts">
  import Icon from "./Icon.svelte";
  let {index,label,path,active,pick,clear}:{index:number,label:string,path:string,active:boolean,pick:()=>void,clear:()=>void}=$props();
</script>
<div class="file-card" class:active data-drop={index} class:loaded={!!path}>
  <button class="drop" title={path||"Chọn tệp Excel"} onclick={pick}>
    <Icon name={path?"file":"folder"} size={27}/>
    <strong>{label}</strong>
    <small>{path?path.split(/[\\/]/).at(-1):"Kéo thả hoặc chọn tệp .xlsx"}</small>
  </button>
  {#if path}<button class="clear" aria-label={"Bỏ tệp "+label} onclick={clear}>×</button>{/if}
</div>
