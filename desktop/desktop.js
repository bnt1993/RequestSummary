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
async function loadAll(pick=false){
  if(state.loading)return;
  const picking=pick===true;
  state.loading=true;
  const warning=id("source-warning");
  const controls=["reload-btn","upload-btn","logout-btn","manage-users"];
  for(const key of controls)id(key).disabled=true;
  updateSourceStatus();
  try{
    const payload=await native(picking?"pick":"read");
    if(!payload)return;
    const {PO,GR,Request}=payload.sheets;
    mapFields(PO,"po");mapFields(GR,"gr");buildRequestReport([Request[0]],[]);
    if(picking)await native("commit");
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
    if(!warning.hidden)id("load-state").textContent=state.loaded?"Chưa cập nhật":"Chưa nạp Excel";
    else if(state.loaded)id("load-state").textContent=activeWorkbookName+" · "+state.poUpdated;
    renderRequestDashboard();
  }
}
