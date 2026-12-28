<script lang="ts">
  import type {ReportResult,Drill} from "../types";
  import {num,fixed,ratio,summary} from "../utils";
  import WorkerTable from "./WorkerTable.svelte";
  let {report,highlight,drill}:{report:ReportResult,highlight:boolean,drill:Drill}=$props();
</script>
<div class="split">
  <WorkerTable groups={report.task_groups} byTask={true} {highlight} {drill}/>
  <div class="subpanel">
    <h3>Tổng hợp theo task</h3>
    <div class="table-box">
      <table><thead><tr><th>TASK</th><th>Số người</th><th>Tổng Frame</th><th>Tổng BBOX</th><th>Frame / giờ</th><th>BBOX / giờ</th><th>Tỉ lệ lỗi Frame</th></tr></thead>
        <tbody>{#each report.task_groups as g}
          <tr><td class="name">{g.task}</td><td>{g.rows.length}</td><td>{num(g.total_work_load)}</td><td>{num(g.total_work_bbox)}</td>
            <td>{fixed(ratio(g.total_work_load,g.total_work_time))}</td><td>{fixed(ratio(g.total_work_bbox,g.total_work_time))}</td>
            <td class="rate">{summary(g)}</td></tr>
        {/each}</tbody>
      </table>
    </div>
  </div>
</div>
