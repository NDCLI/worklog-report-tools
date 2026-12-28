<script lang="ts">
  import type {ReportResult,Diff} from "../types";
  import {num,status,missing,badge,range} from "../utils";
  let {report,inspector=$bindable(),focusPerson="",focusTask=""}:
    {report:ReportResult,inspector:boolean,focusPerson?:string,focusTask?:string}=$props();
  type Entry={person:string,task:string,diffs:Diff[]};
  const options=[["all","Tất cả"],["mismatch","Không khớp"],["pending","Chưa có data / BBOX"],["ok","Khớp"]];
  let active=$state("all");
  let key=$state("");
  const id=(a:Entry)=>JSON.stringify([a.person,a.task]);
  let rows=$derived< Entry[] >(inspector
    ? report.reviewer_audit_rows.map(r=>({person:r.inspector,task:r.task,diffs:r.daily_diffs}))
    : report.all_rows.map(r=>({person:r.annotator,task:r.task,diffs:r.daily_diffs})));
  let visible=$derived(rows.filter(r=>active==="all"||(active==="ok"?!r.diffs.length:r.diffs.some(d=>d.kind.startsWith(active))))
    .sort((a,b)=>a.person.localeCompare(b.person)||a.task.localeCompare(b.task)));
  let selected=$derived(visible.find(r=>id(r)===key)??visible.find(r=>r.person===focusPerson&&(!focusTask||r.task===focusTask))??visible[0]);
  let details=$derived(selected?.diffs.filter(d=>active==="all"||d.kind.startsWith(active))??[]);
  function bad(r:Entry){return r.diffs.filter(d=>d.kind==="mismatch").length}
  function names(d:Diff){return "inspector" in d?[d.inspector,d.annotator]:[d.annotator,d.inspectors.join(", ")]}
  function mode(flag:boolean){inspector=flag;active="all";key=""}
  $effect(()=>{
    if(selected)document.querySelector(".master tr.selected")?.scrollIntoView({block:"nearest"});
  });
</script>
<div class="audit-controls row">
  <div class="segmented">
    <button class={{"active":!inspector}} onclick={()=>mode(false)}>Annotator</button>
    <button class={{"active":inspector}} onclick={()=>mode(true)}>Inspector</button>
  </div>
  <div class="spacer"></div>
  {#each options as [value,text]}
    <button class={{"active":active===value}} onclick={()=>{active=value;key=""}}>{text}</button>
  {/each}
</div>
<div class="split audit">
  <div class="table-box master">
    <table>
      <thead><tr><th>{inspector?"Inspector":"Annotator"}</th><th>Task liên quan</th><th>Trạng thái</th><th>Cần xử lý</th></tr></thead>
      <tbody>{#each visible as r}
        <tr class={{"selected":r===selected}} onclick={()=>key=id(r)}>
          <td class="name"><button class="link" onclick={()=>key=id(r)}>{r.person}</button></td><td class="name">{r.task}</td>
          <td class="center"><span class={"badge "+status(r.diffs)}>{status(r.diffs)==="ok"?"✓ Khớp":status(r.diffs)==="mismatch"?"⚠ Không khớp":r.diffs.every(missing)?"⏳ Chưa nhập BBOX":"⏳ Chưa có data"}</span></td>
          <td class="center">{[bad(r)?bad(r)+" không khớp":"",r.diffs.length>bad(r)?(r.diffs.length-bad(r))+" chờ bổ sung":""].filter(Boolean).join(" · ")||"—"}</td>
        </tr>
      {/each}</tbody>
    </table>
    {#if !visible.length}<p class="empty">Không có dòng phù hợp với bộ lọc.</p>{/if}
  </div>
  <div class="subpanel">
    <h3>{selected?selected.person+" · "+selected.task:"Chi tiết"} <small>{details.length} dòng</small></h3>
    <div class="table-box detail">
      <table><thead><tr>
        <th>Loại</th><th>{inspector?"Inspector":"Annotator"}</th><th>{inspector?"Annotator":"Inspector"}</th>
        <th>Ngày<br/>Work Log</th><th>Ngày<br/>Review</th><th>Task</th><th>Job ID</th><th>Frame<br/>Start ~ End</th>
        <th>Work Log<br/>Frame / BBOX</th><th>Review<br/>Frame / BBOX</th><th>{inspector?"WL Annotator":"Chênh"}<br/>Frame / BBOX</th><th>Nguyên nhân</th>
      </tr></thead>
      <tbody>{#each details as d}
        <tr class={{"warn":d.kind==="mismatch"}}>
          <td><span class={"badge "+status([d])}>{badge(d)}</span></td><td>{names(d)[0]}</td><td>{names(d)[1]||"—"}</td>
          <td>{d.date}</td><td>{d.rw_date||"—"}</td><td>{d.task}</td><td>{d.job_id||"—"}</td><td>{range(d)}</td>
          <td title={d.wl_cells}>{num(d.wl_frames)} / {num(d.wl_bbox)}</td><td title={d.rw_rows}>{num(d.rw_frames)} / {num(d.rw_bbox)}</td>
          {#if "ann_frames" in d}<td title={d.ann_cells}>{num(d.ann_frames)} / {num(d.ann_bbox)}</td>
          {:else}<td>{num(d.wl_frames-d.rw_frames)} / {num(d.wl_bbox-d.rw_bbox)}</td>{/if}
          <td class="reason">{d.reason}<small>{[d.wl_cells,d.rw_rows,"ann_cells" in d?d.ann_cells:""].filter(Boolean).join(" · ")}</small></td>
        </tr>
      {/each}</tbody></table>
      {#if !details.length}<p class="empty">{selected?"✓ Không có sai khác":"Chọn một dòng ở bảng trên."}</p>{/if}
    </div>
  </div>
</div>
