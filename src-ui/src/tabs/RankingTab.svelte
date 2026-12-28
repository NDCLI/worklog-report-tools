<script lang="ts">
  import type {Rank} from "../types";
  import {num,fixed} from "../utils";
  let {ranking}:{ranking:Rank[][]}=$props();
  let perf=$state(false);
</script>
<div class="row"><button class={{"active":!perf}} onclick={()=>perf=false}>Tỉ lệ lỗi Frame (%)</button><button class={{"active":perf}} onclick={()=>perf=true}>Hiệu suất</button></div>
<div class="ranks">
  {#each ["Annotator","Inspector"] as role,i}
    <div class="table-box"><table>
      <thead><tr><th>Hạng</th><th>{role}</th><th>Frame</th><th>BBOX</th><th>Tỉ lệ lỗi</th>{#if perf}<th>Điểm</th>{/if}</tr></thead>
      <tbody>{#each ranking[i+(perf?2:0)] as r,j}
        <tr class={{"positive":j<3}}><td>{j+1}</td><td class="name">{r.name}</td><td>{num(r.load)}</td><td>{num(r.bbox)}</td><td>{fixed(r.error)}%</td>{#if perf}<td>{r.score.toFixed(1)}</td>{/if}</tr>
      {/each}</tbody>
    </table></div>
  {/each}
</div>
