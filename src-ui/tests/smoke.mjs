// Run against the built frontend on CI. No company data or external services.
import {strict as assert} from 'node:assert';
import {chromium} from 'playwright';
import {preview} from 'vite';
import {mkdir} from 'node:fs/promises';

const server=await preview({preview:{host:'127.0.0.1',port:4187,strictPort:true}});
const browser=await chromium.launch();
try {
  await mkdir('screenshots',{recursive:true});
  const page=await browser.newPage({viewport:{width:1350,height:810},permissions:['clipboard-read','clipboard-write']});
  page.setDefaultTimeout(8000);
  const errors=[];
  page.on("pageerror", e=>{console.error(e.message);errors.push(e.message)});
  await page.addInitScript(()=>{
    window.calls=[];
    const callbacks=new Map();
    const people=['ALPHA','BRAVO','CHARLIE','DELTA','ECHO','FOXTROT','GOLF','HOTEL'];
    const tasks=['OD','PPE','DPM_A_TEST'];
    const inspectors=['NGAN','MLINH'];
    const settings={worklog_path:'sample-wl.xlsx',rework_path:'sample-rw.xlsx',dist_path:'sample-dist.xlsx',source_mode:'rework',source_type:'local',theme:'light',sp_wl_url:'',sp_rw_url:'',sp_dist_url:''};
    const diff={date:'2026-12-22',rw_date:'2026-12-23',job_id:'12',wl_frames:60,rw_frames:60,wl_bbox:120,rw_bbox:105,annotator:'ALPHA',task:'OD',kind:'mismatch',reason:'Work Log · Sai ID Job: 12 → 13',inspectors:['NGAN'],wl_range:'0~59',rw_range:'0~59',wl_cells:'A!I5',rw_rows:'Review!R2'};
    window.__TAURI_INTERNALS__={
      metadata:{currentWindow:{label:'main'},currentWebview:{label:'main',windowLabel:'main'}},
      transformCallback:(fn)=>{const id=callbacks.size+1;callbacks.set(id,fn);return id;},
      unregisterCallback:id=>callbacks.delete(id),
      invoke:async(name,params)=>{
        window.calls.push({name,params});
        if(name.startsWith("plugin:event|"))return 1;
        if(name==='startup')return {version:"3.0.1",settings,host:"demo.sharepoint.com",check:false,update_failed:location.search==="?rollback"};
        if(name==='logout')return null;
        if(name==='load_dataset')return {tasks,annotators:Object.fromEntries(people.map(n=>[n,n])),inspectors,min_date:'2026-01-01',max_date:'2026-12-28',warnings:[]};
        if(name==='build_report'){
          const q=params.query;
          const groups=q.tasks.map((task,j)=>{
            const rows=q.people.slice(0,6-j).map((annotator,i)=>({task,annotator,annotator_key:annotator,work_load:100+i*74,work_bbox:800+i*51,work_time:5.5+i,err_first:i,err_second:j,daily_diffs:annotator==='ALPHA'&&task==='OD'?[diff]:[]}));
            const sum=k=>rows.reduce((s,r)=>s+r[k],0);
            return {task,rows,total_work_load:sum('work_load'),total_work_bbox:sum('work_bbox'),total_work_time:sum('work_time'),total_err_first:sum('err_first'),total_err_second:sum('err_second')};
          });
          return {task_groups:groups,all_rows:groups.flatMap(g=>g.rows),annotator_rows:groups[0]?.rows||[],inspector_groups:groups.slice(0,2).map((g,i)=>({...g,inspector:inspectors[i]})),reviewer_audit_rows:inspectors.map(inspector=>({inspector,task:'OD',daily_diffs:[]}))};
        }
        if(name==='export_excel')return 'sample-output.xlsx';
        if(name==='find_onedrive')return ['w.xlsx','r.xlsx','d.xlsx'];
        if(name==='save_settings'||name==='check_update')return null;
        throw Error("Unexpected command "+name);
      }
    };
  });
  await page.goto('http://127.0.0.1:4187');
  const button=name=>page.getByRole('button',{name,exact:true}).first();
  const shot=name=>page.screenshot({path:'screenshots/'+name+'.png'});
  const query=()=>page.evaluate(()=>window.calls.filter(c=>c.name==='build_report').at(-1).params.query);
  await page.locator('td.group').first().waitFor();
  assert.equal((await query()).start,'2026-12-21');
  assert.equal(await page.locator('td.group').first().getAttribute("rowspan"),"6");
  assert.equal(await page.locator('.version').innerText(),'v3.0.1');
  await shot('task');
  await button('Copy bảng').click();
  assert.match(await page.evaluate(()=>navigator.clipboard.readText()),/OD\tALPHA/);
  await page.locator('.area td.name').first().dblclick();
  await page.getByText("⚠ SAI ID JOB",{exact:true}).waitFor();
  assert.equal(await page.locator('.master tbody tr').count(),6);
  assert.ok(await page.locator('.content').evaluate(el=>el.scrollWidth<=el.clientWidth));
  assert.ok(await page.locator('.master').evaluate(el=>el.scrollWidth<=el.clientWidth));
  await shot('audit');
  await button('Không khớp').click();
  assert.equal(await page.locator('.master tbody tr').count(),1);
  await page.getByRole('navigation').getByText('Inspector').click();
  await page.locator('td.group').first().dblclick();
  assert.match(await page.locator('.master .selected').innerText(),/NGAN/);
  await page.getByRole('navigation').getByText('Annotator').click();
  await page.locator('button.person').first().dblclick();
  await page.waitForFunction(()=>window.calls.filter(c=>c.name==='build_report').at(-1).params.query.people.length===1);
  await page.getByText('Hiện lại tất cả',{exact:false}).click();
  await button("Cả tháng").click();
  await page.waitForFunction(()=>window.calls.filter(c=>c.name==='build_report').at(-1).params.query.end==='2026-12-31');
  assert.equal((await query()).people.length,8);
  await page.keyboard.press('Control+f');
  assert.equal(await page.evaluate(()=>document.activeElement.id),'search');
  await button('Tối').click();
  assert.ok(await button('Sáng').evaluate(el=>getComputedStyle(el).backgroundColor!=="rgb(255, 255, 255)"));
  await shot('dark');
  await page.keyboard.press('Control+e');
  await page.locator('dialog input').first().uncheck();
  await button('Chọn nơi lưu').click();
  assert.deepEqual(await page.evaluate(()=>window.calls.find(c=>c.name==='export_excel').params.selected),[false,true,true,true,true]);
  await button('← Đổi nguồn').click();
  await page.getByText('Nguồn dữ liệu',{exact:true}).waitFor();
  await button('Đăng xuất').click();
  await button('Đăng nhập').waitFor();
  assert.equal(await page.evaluate(()=>window.calls.filter(c=>c.name==='logout').length),1);
  await shot('sources');
  await button('Tìm trên OneDrive').click();
  await page.locator('.area td.name').first().waitFor();
  await page.setViewportSize({width:960,height:600});
  await shot('compact');
  assert.ok(await page.locator('.topbar').evaluate(el=>el.scrollWidth<=el.clientWidth));
  await page.goto('http://127.0.0.1:4187/?rollback');
  await page.getByText('Cập nhật không thành công. Đã mở lại phiên bản trước.').waitFor();
  assert.equal(await page.evaluate(()=>window.calls.some(c=>c.name==='check_update')),false);
  assert.deepEqual(errors,[]);
} finally {
  await browser.close();
  await new Promise(resolve=>server.httpServer.close(resolve));
}
