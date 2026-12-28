<script lang="ts">
  import WorkerTable from "./WorkerTable.svelte";
  import type {ReportResult,Drill} from "../types";
  let {report,highlight,drill}:{report:ReportResult,highlight:boolean,drill:Drill}=$props();
</script>
<WorkerTable groups={[{task:"",rows:report.annotator_rows}]} byTask={false} {highlight} {drill}/>
