<script lang="ts">
  import type {DatasetInfo,Query} from "../types";
  import {monthBounds,weeks} from "../utils";
  import Icon from "./Icon.svelte";
  let {info,q=$bindable(),highlight=$bindable(),inspector=$bindable()}:
    {info:DatasetInfo,q:Query,highlight:boolean,inspector:boolean}=$props();
  let month=$state("");
  let search=$state("");
  let isolated=$state("");
  let period=$derived(month||q.start?.slice(0,7)||new Date().toISOString().slice(0,7));
  let field: "inspectors" | "people"=$derived(inspector?"inspectors":"people");
  let names=$derived(inspector?info.inspectors.map(name=>[name,name]):Object.entries(info.annotators).sort((a,b)=>a[1].localeCompare(b[1])));
  let filtered=$derived(names.filter(([,name])=>name.toLowerCase().includes(search.toLowerCase())));
  function apply(dates:string[]){[q.start,q.end]=dates;}
  function reset(){q[field]=names.map(([k])=>k);isolated="";search="";}
  function isolate(key:string,name:string){q[field]=[key];isolated=name;}
  function toggle(k:string){q[field]=q[field].includes(k)?q[field].filter(x=>x!==k):[...q[field],k];isolated="";}
  $effect(()=>{ void inspector; search="";isolated=""; });
</script>
<aside>
  <section>
    <h3><Icon name="calendar"/>Kỳ báo cáo</h3>
    <div class="row month">
      <input aria-label="Tháng và năm" type="month" value={period} onchange={e=>month=e.currentTarget.value}/>
      <button class={{"active":q.start===monthBounds(period)[0]&&q.end===monthBounds(period)[1]}} onclick={()=>apply(monthBounds(period))}>Cả tháng</button>
    </div>
    <div class="weeks">
      {#each weeks(period) as dates,i}
        <button title={dates.join(" → ")} class={{"active":q.start===dates[0]&&q.end===dates[1]}} onclick={()=>apply(dates)}>Tuần {i+1}</button>
      {/each}
    </div>
    <div class="dates">
      <input type="date" aria-label="Ngày bắt đầu" bind:value={q.start}/>→<input type="date" aria-label="Ngày kết thúc" bind:value={q.end}/>
    </div>
  </section>
  <section>
    <h3><Icon name="layers"/>Nguồn tính</h3>
    <div class="segmented">
      <button class={{"active":q.mode==="rework"}} onclick={()=>q.mode="rework"}>Review</button>
      <button class={{"active":q.mode==="worklog"}} onclick={()=>q.mode="worklog"}>Work Log</button>
    </div>
    <label class="check"><input type="checkbox" bind:checked={highlight}/>Tô màu dòng không khớp</label>
  </section>
  <section class="task-selector">
    <div class="row"><h3>Lọc task</h3><small>{q.tasks.length}/{info.tasks.length}</small><div class="spacer"></div>
      <button class="link" onclick={()=>q.tasks=[...info.tasks]}>Tất cả</button>
      <button class="link" onclick={()=>q.tasks=[]}>Bỏ</button>
    </div>
    <div class="list">
      {#each info.tasks as task}
        <label><input type="checkbox" value={task} bind:group={q.tasks}/>{task}</label>
      {/each}
    </div>
  </section>
  <section class="person-selector">
    <div class="segmented">
      <button class={{"active":!inspector}} onclick={()=>inspector=false}>Annotator</button>
      <button class={{"active":inspector}} onclick={()=>inspector=true}>Inspector</button>
    </div>
    <div class="row">
      <input id="search" type="search" placeholder={inspector?"Tìm Inspector…":"Tìm Annotator…"} bind:value={search}/>
      <button class="link" onclick={reset}>Tất cả</button><button class="link" onclick={()=>{q[field]=[];isolated=""}}>Bỏ</button>
    </div>
    {#if isolated}<button class="reset" onclick={reset}>× Hiện lại tất cả · {isolated}</button>{/if}
    <div class="list">
      {#each filtered as [k,name]}
        <button class="person" title="Nhấp đúp để chỉ xem người này" ondblclick={()=>isolate(k,name)} onclick={()=>toggle(k)} aria-pressed={q[field].includes(k)}>
          <span class={["box",{checked:q[field].includes(k)}]}>{q[field].includes(k)?"✓":""}</span>{name}
        </button>
      {/each}
      {#if !filtered.length}<small>Không tìm thấy</small>{/if}
    </div>
  </section>
</aside>
