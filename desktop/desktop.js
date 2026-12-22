let serial=0;
const calls=new Map();
window.chrome.webview.addEventListener("message", ev=>{
  const {id: key,error,result}=ev.data;
  const call=calls.get(key);
  if(!call)return;
  calls.delete(key);
  if(error)call.reject(Error(error));else call.resolve(result);
});
function native(action,fields={}){
  return new Promise((resolve,reject)=>{
    const key=++serial;
    calls.set(key,{resolve,reject});
    window.chrome.webview.postMessage({id:key,action,...fields});
  });
}
async function loadAll(){
  if(state.loading)return;
  state.loading=true;
  const warning=id("source-warning");
  const controls=["reload-btn","upload-btn","logout-btn","manage-users"];
  for(const key of controls)id(key).disabled=true;
  updateSourceStatus();
  try{
    const payload=await native("read");
    if(!payload)return;
    const {PO,GR,Request}=payload.sheets;
    mapFields(PO,"po");mapFields(GR,"gr");buildRequestReport([Request[0]],[]);

    activeWorkbookName=payload.name;
    for(const [kind,data] of [["po",PO],["gr",GR]]){
      acceptSource(kind,{data,updated:payload.updated,globalName:activeWorkbookName});
    }
    requestState.data=Request;
    requestState.updated=payload.updated;
    requestState.sourceError=null;
    reportFresh();
    if(state.reportError||!requestState.loaded)throw Error(errorText(state.reportError||requestState.error));
    warning.hidden=true;
  }catch(error){
    warning.textContent=(state.loaded?"Đang hiển thị dữ liệu cũ. ":"")+errorText(error);
    warning.hidden=false;
    if(!state.loaded){
      rejectSource("po",error);rejectSource("gr",error);
      clearRequestReport(error);reportFresh();
    }
  }finally{
    state.loading=false;
    state.lastChecked=new Date();
    for(const key of controls)id(key).disabled=false;
    updateSourceStatus();
    if(!warning.hidden)id("load-state").textContent=state.loaded?"Chưa cập nhật":"Chưa nạp .db";
    else if(state.loaded)id("load-state").textContent=activeWorkbookName+" · "+state.poUpdated;
    renderRequestDashboard();
  }
}

const sourceKinds=["PO","GR","Request"];
const modal=id("sources-modal");
let sourceBusy=false;
let draftSources=null;
let preview=null;
function syncInfo(message,error=false){
  id("sync-info").textContent=message;
  id("sync-info").classList.toggle("problem",error);
}
function sourceControls(busy){
  sourceBusy=busy;
  for(const el of modal.querySelectorAll("button,select"))el.disabled=busy;
  if(!busy)id("sync-data").disabled=!draftSources||sourceKinds.some(k=>!draftSources[k].Path||!draftSources[k].Sheet);
}
function invalidatePreview(){
  id("po-preview").replaceChildren();
  preview=null;
  id("sync-data").textContent="Kiểm tra và đối chiếu";
  syncInfo("");
}
function renderSources(){
  const list=id("sources-list");list.replaceChildren();
  const configured=sourceKinds.filter(k=>draftSources[k].Path&&draftSources[k].Sheet).length;
  id("ready-count").textContent=preview?"Đã đối chiếu":configured+"/3 nguồn đã chọn";
  for(const kind of sourceKinds){
    const src=draftSources[kind];
    const row=document.createElement("div");row.className="src-row";
    const name=document.createElement("div");
    const title=document.createElement("b");title.className="src-name";title.textContent=kind;
    const count=document.createElement("small");count.id="count-"+kind;
    count.textContent=preview?fmt(preview.sheets[kind].length-1)+" dòng":src.Modified?fmt(src.Count)+" đã lưu":"";
    name.append(title,count);
    const hint=document.createElement("small");
    hint.textContent=({GR:"Material document list",Request:"Order sparepart list · WK",PO:"PO.xlsx"})[kind];
    name.append(hint);
    row.dataset.kind=kind;
    const file=document.createElement("div");file.className="src-file";file.id="path-"+kind;
    file.textContent=src.Selected?"Danh sách đã chọn":src.Path||"Chưa chọn dữ liệu";
    const members=preview?.sources[kind].Files||src.Files;
    if(members){
      const details=document.createElement("details"),summary=document.createElement("summary");
      summary.textContent=members.length+" file Excel";
      details.append(summary);
      details.open=!!src.Selected;
      for(const [index,item] of members.entries()){
        const line=document.createElement("small");
        line.textContent=item.Name+(item.Sheet?" · "+item.Sheet+" · "+fmt(item.Count)+" dòng":"");
        if(src.Selected){
          line.title=src.Selected[index];line.className="file-row";
          const remove=document.createElement("button");remove.className="remove-source";remove.textContent="×";
          remove.title="Bỏ khỏi danh sách · "+src.Selected[index];remove.setAttribute("aria-label","Bỏ "+item.Name);
          remove.onclick=()=>choose("remove",index);line.append(remove);
        }
        details.append(line);
      }
      file.append(details);
    }
    const select=document.createElement("select");select.setAttribute("aria-label","Sheet "+kind);select.id="sheet-"+kind;
    if(!src.Sheet)select.add(new Option("Chọn sheet",""));
    for(const option of src.Options)select.add(new Option(option,option));
    select.value=src.Sheet;
    select.onchange=()=>{
      src.Sheet=select.value;
      src.Modified=0;
      invalidatePreview();renderSources();sourceControls(false);
    };
    const pick=document.createElement("button");
    pick.className="button";pick.id="pick-"+kind;pick.textContent=src.Path?"Chọn lại file":"Chọn file";
    pick.setAttribute("aria-label","Chọn file "+kind);
    const choose=async (action,index)=>{
      invalidatePreview();renderSources();sourceControls(true);syncInfo("Đang chọn file "+kind+"…");
      try{
        const selected=await native(action,{kind,index});
        if(selected){draftSources[kind]=selected;invalidatePreview();renderSources()}
        else syncInfo("");
      }catch(e){syncInfo(kind+" · "+e.message,true)}
      finally{sourceControls(false)}
    };
    pick.onclick=()=>choose("pick");
    const actions=document.createElement("div");actions.className="source-pickers";
    actions.append(pick);
    if(src.Path&&(!src.Files||src.Selected)){
      const add=document.createElement("button");add.className="button";add.id="append-"+kind;add.textContent="+ Thêm file";add.onclick=()=>choose("append");actions.append(add);
    }
    {
      const folder=document.createElement("button");folder.className="button";
      folder.id="folder-"+kind;folder.textContent=src.Files&&!src.Selected?"Đổi thư mục":"Chọn thư mục";
      folder.onclick=()=>choose("folder");actions.append(folder);
    }
    row.append(name,file,select,actions);list.append(row);
  }
  const me=preview?.sources.ME56||draftSources.ME56;
  const box=document.createElement("div");box.className="src-row";
  box.innerHTML='<div><b class="src-name">ME56</b><small>PR · Tùy chọn</small></div><div class="src-file"></div><small></small><div class="source-pickers"><button type="button" class="button" id="me56-pick">Chọn TXT</button><button type="button" class="button" id="me56-clear">Bỏ chọn</button></div>';
  box.children[1].textContent=me?.Path||"Chọn ME56.txt để tự điền PR";
  box.children[2].textContent=me?fmt(me.Count)+" dòng":"";
  list.append(box);
  id("me56-clear").hidden=!me;
  async function selectMe(clear){
    invalidatePreview();sourceControls(true);
    try{
      const next=await native("me56",{clear:clear?"yes":"no"});
      if(next){if(clear)delete draftSources.ME56;else draftSources.ME56=next;}
    }catch(e){syncInfo(e.message,true)}
    finally{renderSources();sourceControls(false)}
  }
  id("me56-pick").onclick=()=>selectMe(false);
  id("me56-clear").onclick=()=>selectMe(true);
}
async function openSources(){
  if(currentUser?.role!=="admin"||state.loading)return;
  invalidatePreview();
  draftSources=null;
  id("sources-list").replaceChildren();
  id("db-location").textContent="";
  id("db-time").textContent="";
  sourceControls(true);modal.showModal();
  try{
    const config=await native("sources");
    draftSources=config.sources;
    renderSources();
    id("db-location").textContent=config.location;
    id("db-time").textContent=state.loaded?"Đồng bộ lần cuối · "+state.poUpdated:"Chưa có bản dữ liệu đã lưu";
  }catch(e){syncInfo(e.message,true)}
  finally{sourceControls(false)}
}
function reconcile(sheets){
  const {PO,GR,Request}=sheets;
  const g=mapFields(GR,"gr");
  const all=buildReport(PO,GR,false,false).rows;
  const requests=buildRequestReport(Request,all,{poReady:true,grReady:true});
  const mapping={
    PO:all.map(r=>[r.po,r.item,r.material,r.description,r.poDate,r.unit,r.poQty,r.grQty,r.remain,r.status]),
    GR:GR.slice(1).map(r=>[normalizeCode(cell(r,g.po)),itemCode(cell(r,g.item)),normalizeCode(cell(r,g.material)),
      normalizeCode(cell(r,g.movement)),number(cell(r,g.qty)),unitCode(cell(r,g.unit)),excelDate(cell(r,g.date)),normalizeCode(cell(r,g.doc)),itemCode(cell(r,g.docItem))]),
    Request:requests.map(r=>[r.po,r.sap,r.description,r.date,r.qty,r.unit,r.poQty,r.grQty,r.status,r.link])
  };
  const matched=requests.filter(r=>r.matches.length>0).length;
  const issues=all.filter(r=>r.issues.length>0).length;
  return {mapping,matched,issues};
}
modal.oncancel=event=>{event.preventDefault();if(!sourceBusy)id("source-cancel").click()};
id("source-cancel").onclick=async()=>{
  sourceControls(true);
  try{await native("discard");modal.close();preview=null;draftSources=null}
  catch(e){syncInfo(e.message,true)}
  finally{sourceControls(false)}
};
id("sync-data").onclick=async()=>{
  sourceControls(true);
  try{
    if(!preview){
      syncInfo("Đang đọc ba nguồn Excel và đối chiếu…");
      const choices=Object.fromEntries(sourceKinds.map(k=>[k,draftSources[k].Sheet]));
      const batch=await native("stage",{choices});
      const {mapping,matched,issues}=reconcile(batch.sheets);
      const empty=sourceKinds.filter(k=>!mapping[k].length);
      preview={sheets:batch.sheets,sources:batch.sources,mapping};
      renderSources();
      for(const key of sourceKinds){
        const stat=document.createElement("b");stat.className="preview-count";stat.textContent=key+"  "+fmt(mapping[key].length)+" dòng";
        id("po-preview").append(stat);
      }
      const missing=mapping.Request.filter(r=>!r[0]).length;
      const panel=id("po-preview");
      let writing=false;
      for(const c of batch.changes){
        if(!c.add&&!c.notes&&!c.rows.length&&!c.ambiguous&&!c.pr.length&&!c.conflicts.length)continue;
        const box=document.createElement("details"),label=document.createElement("summary");
        label.textContent=c.file+" · "+c.notes+" ghi chú cập nhật · "+(c.add?"Thêm cột PO No. · ":"")+c.rows.length+" PO · "+c.pr.length+" PR tự điền · "+c.conflicts.length+" cảnh báo · "+c.ambiguous+" dòng trùng ngày cần kiểm tra";
        label.style.cursor="pointer";box.append(label);
        for(const r of c.rows){
          const line=document.createElement("div");
          line.textContent="Dòng "+r.Row+" · SAP "+r.Sap+" ("+r.Requested+") → PO "+r.Po+" ("+r.Ordered+")";
          box.append(line);
        }
        for(const r of c.pr.concat(c.conflicts)){
          const line=document.createElement("div");
          line.textContent=typeof r==="string"?r:"Dòng "+r.Row+" · SAP "+r.Sap+" · PO "+(r.Po||"—")+" → PR "+r.Pr;
          if(typeof r==="string")line.style.background=r.includes("Lệch SL")?"#ffe699":"#ffd6d6";
          box.append(line);
        }
        panel.append(box);
        if(c.add||c.notes||c.rows.length||c.pr.length)writing=true;
      }
      if(writing){
        const note=document.createElement("strong");
        note.textContent="Khi lưu, ứng dụng sẽ sửa file Request gốc và giữ bản cũ trong RequestSummary-Backups. Đóng file Excel trước khi lưu.";
        panel.append(note);
      }
      const summary=(batch.sources.ME56?"ME56 · "+fmt(batch.changes.reduce((sum,c)=>sum+c.pr.length,0))+" PR sẽ điền. ":"")+(missing?fmt(missing)+" dòng chưa xác định được PO. ":"")+fmt(matched)+" / "+fmt(mapping.Request.length)+" yêu cầu khớp số PO và mã SAP. "+fmt(issues)+" dòng PO cần kiểm tra.";
      syncInfo(summary+(empty.length?" Chú ý, nguồn chỉ có tiêu đề: "+empty.join(", ")+".":"")+" Chưa ghi vào cơ sở dữ liệu.",!!empty.length);
      id("sync-data").textContent=writing?"Ghi PR/PO vào Excel và lưu .db":"Lưu vào .db";
    }else{
      syncInfo("Đang ghi dữ liệu…");
      await native("commit",{mapping:preview.mapping});
      preview=null;draftSources=null;
      modal.close();
      await loadAll();
    }
  }catch(e){
    invalidatePreview();if(draftSources)renderSources();
    const bad=sourceKinds.find(k=>e.message.startsWith(k+" ·"));
    if(bad){
      const row=id("pick-"+bad).closest(".src-row");
      row.style.outline="2px solid #de6464";
      row.scrollIntoView({block:"nearest"});
    }
    syncInfo(e.message,true);
  }finally{sourceControls(false)}
};

const layoutToggle=document.createElement("button");
layoutToggle.className="button";layoutToggle.id="toggle-layout";
layoutToggle.textContent="Thu gọn";layoutToggle.title="Ẩn thẻ tổng quan để xem thêm dòng";
id("reload-btn").after(layoutToggle);
layoutToggle.onclick=()=>{
  const compact=document.body.classList.toggle("dense-view");
  layoutToggle.textContent=compact?"Mở rộng":"Thu gọn";
  layoutToggle.setAttribute("aria-pressed",String(compact));scheduleFixedHeaders();
};
document.addEventListener("keydown",e=>{
  if(!currentUser||document.querySelector("dialog[open]")||!(e.ctrlKey&&e.key.toLowerCase()==="k"))return;
  const input=id(activeReportTab==="po"?"search":activeReportTab==="request"?"request-search":"dash-search");
  if(input){e.preventDefault();input.focus();input.select()}
});
for(const key of ["search","request-search","dash-search"])id(key).title="Tìm kiếm (Ctrl + K)";
for(const body of [id("report-body"),id("request-body")]){
  body.addEventListener("click",event=>{
    const tr=event.target.closest("tr");if(!tr)return;
    body.querySelectorAll(".row-selected").forEach(x=>x.classList.remove("row-selected"));
    tr.classList.add("row-selected");
  });
}
