<script lang="ts">
  import {onMount,untrack} from "svelte";
  import {invoke} from "@tauri-apps/api/core";
  import {listen} from "@tauri-apps/api/event";
  import {getCurrentWebview} from "@tauri-apps/api/webview";
  import type {Startup,DatasetInfo,ReportResult,Query,Update} from "./types";
  import {latest,tableTSV,iso,num} from "./utils";
  import Sidebar from "./components/Sidebar.svelte";
  import TopBar from "./components/TopBar.svelte";
  import Toast from "./components/Toast.svelte";
  import WelcomePage from "./components/WelcomePage.svelte";
  import UpdateBanner from "./components/UpdateBanner.svelte";
  import UpdateDialog from "./components/UpdateDialog.svelte";
  import ExportDialog from "./components/ExportDialog.svelte";
  import TaskTab from "./tabs/TaskTab.svelte";
  import AnnotatorTab from "./tabs/AnnotatorTab.svelte";
  import InspectorTab from "./tabs/InspectorTab.svelte";
  import RankingTab from "./tabs/RankingTab.svelte";
  import AuditTab from "./tabs/AuditTab.svelte";

  let {initial}:{initial:Startup}=$props();
  const settings=untrack(()=>initial.settings);
  let host=$state(untrack(()=>initial.host));
  let dark=$state(settings.theme==="dark");
  let paths=$state([settings.worklog_path,settings.rework_path,settings.dist_path]);
  let links=$state([settings.sp_wl_url,settings.sp_rw_url,settings.sp_dist_url]);
  let source=$state(settings.source_type||"local");
  let info=$state.raw<DatasetInfo|null>(null);
  let report=$state.raw<ReportResult|null>(null);
  let q=$state<Query>({start:"",end:"",mode:settings.source_mode||"rework",people:[],tasks:[],inspectors:[]});
  let workspace=$state(false), highlight=$state(true), inspector=$state(false);
  let tab=$state(0), hover=$state(-1), progress=$state(0);
  let focusPerson=$state(""), focusTask=$state("");
  let working=$state(""), preparing=$state(false),background=$state(false);
  let error=$state(false), message=$state("");
  let dialog=$state(""), update=$state.raw<Update|null>(null);
  let busy=$derived(!!working);
  let ready=$derived(workspace&&!!report&&!busy&&!preparing);
  let area=$state<HTMLDivElement>();
  let lastTable:HTMLTableElement|null=null;
  let timer:number, revision=0, generation=0, loginSync=false;
  let queue=Promise.resolve();
  const tabs=["Task","Annotator","Inspector","Kiểm tra dữ liệu"];
  const showRanking=false;
  function toast(text:unknown,fail=false){
    window.clearTimeout(timer);message=String(text);error=fail;
    timer=window.setTimeout(()=>message="",fail?9000:3500);
  }
  function save(){
    Object.assign(settings,{
      theme:dark?"dark":"light",source_mode:q.mode,source_type:source,
      worklog_path:paths[0],rework_path:paths[1],dist_path:paths[2],
      sp_wl_url:links[0],sp_rw_url:links[1],sp_dist_url:links[2]
    });
    return invoke("save_settings",{settings:{...settings}}).catch(e=>toast(e,true));
  }
  function select(index:number){
    tab=index;lastTable=null;focusPerson="";focusTask="";
    if(index!==3)inspector=index===2;
  }
  function drill(isInspector:boolean,name:string,task=""){
    select(3);inspector=isInspector;focusPerson=name;focusTask=task;
  }
  // Serialize IPC report requests. A slow calculation must never replace a newer filter.
  $effect(()=>{
    const data=info, visible=workspace;
    const query=$state.snapshot(q);
    const token=++revision;
    if(!data||!visible)return;
    if(!query.start||!query.end||query.end<query.start){report=null;preparing=false;return}
    preparing=true;
    const timeout=window.setTimeout(()=>{
      queue=queue.then(async()=>{
        if(token!==revision)return;
        try{
          const result=await invoke<ReportResult>("build_report",{query});
          if(token===revision)report=result;
        }catch(e){if(token===revision){report=null;toast(e,true)}}
        finally{if(token===revision)preparing=false}
      });
    },110);
    return ()=>window.clearTimeout(timeout);
  });
  $effect(()=>{if(info&&q.mode!==settings.source_mode)untrack(()=>void save())});
  async function load(input:string[],kind:string,preserve=false){
    const stamp=++generation;
    working="Đang đọc dữ liệu Excel";progress=5;
    try{
      const data=await invoke<DatasetInfo>("load_dataset",{paths:input});
      if(stamp!==generation)return;
      const [start,end]=latest(data.max_date||iso(new Date()));
      const all=Object.keys(data.annotators);
      const keep=(keys:string[],old:string[],selected:string[])=>preserve&&old.length!==selected.length?keys.filter(k=>selected.includes(k)):[...keys];
      q={start:preserve?q.start:start,end:preserve?q.end:end,mode:q.mode,
        people:keep(all,Object.keys(info?.annotators??{}),q.people),
        tasks:keep(data.tasks,info?.tasks??[],q.tasks),
        inspectors:keep(data.inspectors,info?.inspectors??[],q.inspectors)};
      info=data;paths=[...input];source=kind;workspace=true;report=null;
      if(!preserve)select(0);
      await save();
      if(data.warnings.length)toast(data.warnings.join(" · "),true);
    }catch(e){toast(e,true)}
    finally{if(stamp===generation){working="";progress=0}}
  }
  async function login(syncAfter:boolean){
    loginSync=syncAfter;
    const url=links.find(s=>s.trim());
    if(!url){toast("Nhập liên kết SharePoint trước.",true);return}
    await invoke("open_sp_login",{url});
  }
  async function sync(force=false,silent=false){
    if(!host){if(!silent)await login(true);return}
    if(background||busy)return;
    const stamp=generation;
    if(silent)background=true;else working="Đang đồng bộ SharePoint";
    try{
      const data=await invoke<string[]>("sync_sharepoint",{urls:[...links],forceDownload:force});
      if(stamp!==generation||(silent&&(!workspace||source!=="sharepoint")))return;
      await load(data,"sharepoint",workspace);
    }catch(e){toast(e,true)}
    finally{background=false;if(stamp===generation){working="";progress=0}}
  }
  async function reload(){
    if(busy)return;
    if(source==="sharepoint")await sync(true);else await load([...paths],source,true);
  }
  async function copy(){
    if(!area)return;
    const table=lastTable?.isConnected?lastTable:
      area.querySelector<HTMLTableElement>(".detail table:has(tbody tr)")||area.querySelector<HTMLTableElement>("table");
    if(!table?.tBodies[0]?.rows.length){toast("Không có dữ liệu để sao chép.",true);return}
    const tsv=tableTSV(table);
    try{await navigator.clipboard.writeText(tsv)}
    catch{
      const box=document.createElement("textarea");box.value=tsv;document.body.append(box);box.select();
      const ok=document.execCommand("copy");box.remove();if(!ok)throw Error("Không truy cập được clipboard.");
    }
    toast("Đã sao chép bảng để dán vào Excel.");
  }
  async function exportFile(selected:boolean[]){
    dialog="";working="Đang xuất Excel";
    try{
      const path=await invoke<string|null>("export_excel",{selected,highlight});
      if(path)toast("Đã lưu "+path);
    }catch(e){toast(e,true)}finally{working=""}
  }
  async function check(manual=false){
    try{
      update=await invoke<Update|null>("check_update");
      if(manual){if(update)dialog="update";else toast("Bạn đang dùng phiên bản mới nhất.")}
    }catch(e){if(manual)toast(e,true)}
  }
  async function action(name:string){
    try{
      switch(name){
        case "version":await check(true);break;
        case "update":
          dialog="";working="Đang tải và xác minh bản cập nhật";
          try{await invoke("apply_update",{version:update?.version})}finally{working=""}break;
        case "theme":dark=!dark;await save();break;
        case "reload":await reload();break;
        case "home":case "sp":
          generation++;workspace=false;working="";
          if(name==="sp")window.setTimeout(()=>document.querySelector<HTMLInputElement>(".url input")?.focus(),50);
          break;
        case "login":await login(false);break;
        case "logout":
          loginSync=false;
          working="Đang đăng xuất SharePoint";
          try {
            await invoke("logout");
            host=null;
            toast("Đã đăng xuất SharePoint.");
          } finally {working=""}
          break;
        case "sync":await sync();break;
        case "drive":{
          const files=await invoke<string[]>("find_onedrive");
          if(!files[0]&&!files[1]){toast("Không tìm thấy file trong thư mục OneDrive.",true);return}
          await load(files,"onedrive");break;
        }
        case "open":await load([...paths],paths.every((p,i)=>p===[settings.worklog_path,settings.rework_path,settings.dist_path][i])?source:"local");break;
        case "copy":if(ready)await copy();break;
        case "export":if(ready)dialog="export";break;
      }
    }catch(e){toast(e,true)}
  }
  async function pick(i:number){
    if(busy)return;
    try{const path=await invoke<string|null>("pick_excel");if(path)paths[i]=path}
    catch(e){toast(e,true)}
  }
  function keyboard(e:KeyboardEvent){
    if(dialog)return;
    if(e.key==="F5"){e.preventDefault();if(workspace)void action("reload");return}
    if(!e.ctrlKey||!workspace)return;
    const k=e.key.toLowerCase();
    if(k==="c"&&e.target instanceof HTMLInputElement)return;
    if(k==="f"){e.preventDefault();document.getElementById("search")?.focus()}
    if(k==="c"||k==="e"){e.preventDefault();void action(k==="c"?"copy":"export")}
  }
  function track(e:Event){
    const table=(e.target as Element)?.closest("table");if(table)lastTable=table;
  }
  onMount(()=>{
    const events=Promise.all([
      listen<number>("progress",e=>progress=e.payload),
      listen<string>("sp-login-success",async e=>{
        host=e.payload;toast("Đã đăng nhập SharePoint.");await save();
        if(loginSync){loginSync=false;await sync()}
      }),
      listen<string>("sp-login-error",e=>toast(e.payload,true)),
      getCurrentWebview().onDragDropEvent(({payload:p})=>{
        if(workspace||busy||p.type==="leave"){hover=-1;return}
        const el=document.elementFromPoint(p.position.x/devicePixelRatio,p.position.y/devicePixelRatio);
        const target=el?.closest<HTMLElement>("[data-drop]");
        hover=target?Number(target.dataset.drop):-1;
        if(p.type==="drop"){
          const dropped=p.paths.filter(s=>s.toLowerCase().endsWith(".xlsx"));
          if(!dropped.length)toast("Chỉ nhận tệp Excel .xlsx.",true);
          for(const path of dropped){
            const idx=dropped.length===1&&hover!==-1?hover:/distribution/i.test(path)?2:/inspection|rework/i.test(path)?1:/work_log/i.test(path)?0:paths.indexOf("");
            if(idx>=0)paths[idx]=path;
          }
          hover=-1;
        }
      })
    ]);
    if(initial.update_failed)toast("Cập nhật không thành công. Đã mở lại phiên bản trước.",true);
    else void check();
    if(paths[0]||paths[1]){
      workspace=true;
      void load([...paths],source).then(()=>{
        if(!info){workspace=false;return}
        if(source==="sharepoint"&&host)void sync(false,true);
      });
    }
    return ()=>{void events.then(list=>list.forEach(off=>off()));window.clearTimeout(timer)};
  });
</script>
<svelte:window onkeydown={keyboard}/>
<div class="shell" data-theme={dark?"dark":"light"}>
  <TopBar version={initial.version} {workspace} {busy} {ready} {dark} {action}/>
  {#if update}<UpdateBanner {update} open={()=>dialog="update"} close={()=>update=null}/>{/if}
  {#if workspace&&info}
    <div class="workspace">
      <Sidebar {info} bind:q bind:highlight bind:inspector/>
      <section class="content">
        <nav>
          {#each tabs as name,i}
            <button class={{"current":tab===i}} onclick={()=>select(i)}>{name}</button>
          {/each}
          {#if showRanking}<button class={{"current":tab===4}} onclick={()=>select(4)}>Bảng xếp hạng</button>{/if}
          <div class="spacer"></div>
          <small>{q.start} → {q.end}</small>
        </nav>
        <div class="area" bind:this={area} onpointerdown={track} onfocusin={track} role="region" aria-label="Bảng báo cáo">
          {#if report}
            {#if tab===0}<TaskTab {report} {highlight} {drill}/>
            {:else if tab===1}<AnnotatorTab {report} {highlight} {drill}/>
            {:else if tab===2}<InspectorTab {report} {drill}/>
            {:else if tab===3}<AuditTab {report} bind:inspector {focusPerson} {focusTask}/>
            {:else}<RankingTab ranking={report.ranking}/>{/if}
          {:else}<p class="empty">{preparing||busy?"Đang tính báo cáo…":"Chọn khoảng ngày hợp lệ để xem báo cáo."}</p>{/if}
        </div>
      </section>
    </div>
    <footer class="row">
      <span class="dot"></span>{source==="sharepoint"?"SharePoint":source==="onedrive"?"OneDrive":"Tệp trên máy"}
      <span>{q.mode==="rework"?"Review":"Work Log"}</span>
      {#if report}<span>{report.task_groups.length} task</span><span>{report.annotator_rows.length} annotator</span>
        <span>{num(report.annotator_rows.reduce((sum,r)=>sum+r.work_load,0))} frame</span>{/if}
      <div class="spacer"></div>{background?"Đồng bộ nền…":working||(preparing?"Đang tính…":"Nhấp đúp một dòng để kiểm tra dữ liệu")}
    </footer>
  {:else if workspace}<p class="loading">Đang mở báo cáo…</p>
  {:else}<WelcomePage bind:links bind:paths {host} {hover} {busy} {action} {pick}/>{/if}
  {#if busy||background||preparing}<div class="progress"><div class={{"rolling":!progress}} style:width={(progress||35)+"%"}></div></div>{/if}
  {#if dialog==="export"}<ExportDialog save={exportFile} close={()=>dialog=""}/>
  {:else if dialog==="update"&&update}<UpdateDialog version={initial.version} {update} apply={()=>action("update")} close={()=>dialog=""}/>{/if}
  <Toast {message} {error}/>
</div>
