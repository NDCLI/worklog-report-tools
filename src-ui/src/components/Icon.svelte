<script lang="ts">
  import {icons} from "../icons";
  let {name,size=16}:{name:keyof typeof icons,size?:number}=$props();
</script>
<span class="icon" aria-hidden="true" style:width={size+"px"} style:height={size+"px"}>{@html icons[name]}</span>
