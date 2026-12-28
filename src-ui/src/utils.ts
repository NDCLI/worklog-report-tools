import type {Diff, AggregatedRow, InspectorSummary, TaskSummary} from './types';
export const num = (n:number) => n.toLocaleString("en-US",{maximumFractionDigits:2});
export const fixed = (n:number) => n.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});
export const ratio = (a:number,b:number) => b>0?a/b:0;
export const rate = (a:number,b:number) => fixed(100*ratio(a,b))+"%";
export function recall(g:InspectorSummary){
  return g.total_err_first+g.total_err_second>0?rate(g.total_err_first,g.total_err_first+g.total_err_second):"100.00%";
}
export function totalErrors(r:AggregatedRow) {
  return (r.task.endsWith("_REW")?0:r.err_first)+r.err_second;
}
export function summary(g:TaskSummary) {
  return rate(g.rows.reduce((a,r)=>a+totalErrors(r),0),g.total_work_load);
}
export function status(diffs:Diff[]) {
  return diffs.some(d=>d.kind==="mismatch")?"mismatch":diffs.length?"pending":"ok";
}
export function missing(d:Diff){
  return d.kind==="pending_rework"&&((d.rw_frames>0&&d.wl_bbox>0&&d.rw_bbox<=0)||(d.wl_frames>0&&d.rw_bbox>0&&d.wl_bbox<=0));
}
export function badge(d:Diff) {
  if(missing(d))return "⏳ Chưa nhập BBOX";
  if(d.kind==="pending_rework")return "⏳ Chưa có data";
  const task=d.reason.includes("Sai Task");
  const id=/Sai ID Job|Lệch ID Job|Sai Task & ID Job|Sai Task\/ID Job/.test(d.reason);
  if(task&&id)return "⚠ SAI TASK / ID";
  if(task)return "⚠ SAI TASK";
  if(d.reason.includes("Sai Frame"))return "⚠ SAI FRAME";
  if(id)return "⚠ SAI ID JOB";
  return "⚠ KHÔNG KHỚP";
}
export function range(d:Diff) {
  if ("ann_range" in d) return [d.wl_range&&"WL Inspector: "+d.wl_range,
    d.rw_range&&d.rw_range!==d.wl_range&&"RW: "+d.rw_range,
    d.ann_range&&d.ann_range!==d.wl_range&&"Ann: "+d.ann_range].filter(Boolean).join(" | ")||"—";
  return d.wl_range&&d.rw_range&&d.wl_range!==d.rw_range
    ? "Work Log:"+d.wl_range+" ≠ Review:"+d.rw_range
    : (d.wl_range||d.rw_range||"—");
}
export const iso=(d:Date)=>d.toISOString().slice(0,10);
export const shift=(day:string,n:number)=>iso(new Date(Date.parse(day)+n*86400000));
export function latest(day:string){
  const sunday=shift(day,-new Date(day).getUTCDay());
  return [shift(sunday,-6),sunday];
}
export function monthBounds(month:string){
  const [y,m]=month.split("-").map(Number);
  return [month+"-01",iso(new Date(Date.UTC(y,m,0)))];
}
export function weeks(month:string){
  const [a,z]=monthBounds(month);
  const out:string[][]=[];
  for(let mon=shift(a,(8-new Date(a).getUTCDay())%7);mon<=z;mon=shift(mon,7)){
    out.push([mon,shift(mon,6)]);
  }
  return out;
}
export function tableTSV(table:HTMLTableElement){
  const grid:string[][]=[];
  for(const [r,row] of Array.from(table.rows).entries()){
    grid[r]??=[];
    let c=0;
    for(const cell of Array.from(row.cells)){
      while(grid[r][c]!==undefined)c++;
      const value=cell.innerText.replace(/[\n\t\r]+/g," ").trim();
      for(let i=0;i<cell.rowSpan;i++){
        grid[r+i]??=[];
        for(let j=0;j<cell.colSpan;j++)grid[r+i][c+j]=j?"":value;
      }
      c+=cell.colSpan;
    }
  }
  return grid.map(row=>row.join("\t")).join("\r\n");
}
