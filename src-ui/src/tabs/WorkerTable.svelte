<script lang="ts">
  import type {AggregatedRow,Drill} from "../types";
  import {num,fixed,ratio,rate,status,totalErrors} from "../utils";
  let {groups,byTask,highlight,drill}:{groups:{task:string,rows:AggregatedRow[]}[],byTask:boolean,highlight:boolean,drill:Drill}=$props();
</script>
<div class="table-box">
  <table>
    <thead><tr>
      {#if byTask}<th>TASK</th>{/if}<th>Annotator</th>
      <th>Work<br/>Load</th><th>Work<br/>BBOX</th><th>Work<br/>Time</th>
      <th>1st Error<br/>Frame</th><th>2nd Error<br/>Frame</th><th>FRAME<br/>/ Hour</th><th>BBOX<br/>/ Hour</th>
      <th>1st Error<br/>Rate</th><th>2nd Error<br/>Rate</th><th>Total Error<br/>Rate</th>
    </tr></thead>
    <tbody>
      {#each groups as g}
        {#each g.rows as a,i}
          <tr class:break-row={byTask&&i===0} class:warn={highlight&&status(a.daily_diffs)==="mismatch"}
            ondblclick={()=>drill(false,a.annotator,byTask?a.task:undefined)} title="Nhấp đúp để kiểm tra dữ liệu">
            {#if byTask&&i===0}<td class="group" rowspan={g.rows.length}>{g.task}</td>{/if}
            <td class="name">{a.annotator}</td>
            {#each [a.work_load,a.work_bbox,a.work_time,a.err_first,a.err_second] as value}<td>{num(value)}</td>{/each}
            <td class="metric">{fixed(ratio(a.work_load,a.work_time))}</td><td class="metric">{fixed(ratio(a.work_bbox,a.work_time))}</td>
            <td>{rate(a.err_first,a.work_load)}</td><td>{rate(a.err_second,a.work_load)}</td><td class="rate">{rate(totalErrors(a),a.work_load)}</td>
          </tr>
        {/each}
      {/each}
    </tbody>
  </table>
  {#if !groups.some(g=>g.rows.length)}<p class="empty">Không có dữ liệu trong bộ lọc này.</p>{/if}
</div>
