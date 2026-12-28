<script lang="ts">
  import type {ReportResult,Drill} from "../types";
  import {num,fixed,ratio,rate,recall} from "../utils";
  let {report,drill}:{report:ReportResult,drill:Drill}=$props();
  const totals=["total_work_load","total_work_bbox","total_work_time","total_err_first","total_err_second"] as const;
</script>
<div class="table-box">
  <table>
    <thead><tr><th>INSPECTOR</th><th>Annotator</th><th>Work Load</th><th>Work BBOX</th><th>Work Time</th>
      <th>1st Error<br/>Frame</th><th>2nd Error<br/>Frame</th><th>FRAME<br/>/ Hour</th><th>BBOX<br/>/ Hour</th><th>Error Rate<br/>Frame</th><th>1st Inspector<br/>Recall</th>
    </tr></thead>
    <tbody>
      {#each report.inspector_groups as g}
        {#each g.rows as a,i}
          <tr class={{"break-row":i===0}} ondblclick={()=>drill(true,g.inspector)} title="Nhấp đúp để kiểm tra Inspector">
            {#if i===0}<td class="group" rowspan={g.rows.length}>{g.inspector}</td>{/if}
            <td class="name">{a.annotator}</td>
            {#each [a.work_load,a.work_bbox,a.work_time,a.err_first,a.err_second] as v}<td>{num(v)}</td>{/each}
            {#if i===0}
              <td class="metric" rowspan={g.rows.length}>{fixed(ratio(g.total_work_load,g.total_work_time))}</td>
              <td class="metric" rowspan={g.rows.length}>{fixed(ratio(g.total_work_bbox,g.total_work_time))}</td>
              <td class="rate" rowspan={g.rows.length}>{rate(g.total_err_second,g.total_work_load)}</td>
              <td class="positive" rowspan={g.rows.length}>{recall(g)}</td>
            {/if}
          </tr>
        {/each}
      {/each}
    </tbody>
    {#if report.inspector_groups.length}
      <tfoot><tr><td colspan="2" class="name">Tổng</td>
        {#each totals as k}<td>{num(report.inspector_groups.reduce((sum,g)=>sum+g[k],0))}</td>{/each}<td colspan="4"></td>
      </tr></tfoot>
    {/if}
  </table>
  {#if !report.inspector_groups.length}<p class="empty">Không có dữ liệu Inspector trong kỳ này.</p>{/if}
</div>
