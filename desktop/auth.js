let setup=false;
async function enter(action,password=""){
  id("auth-error").textContent="";
  const buttons=["sign","view","admin","back"];
  for(const key of buttons)id(key).disabled=true;
  try{
    const result=await native(action,{password});
    id("auth").reset();
    applyPermissions({username:"",role:result.admin?"admin":"viewer"});
    await loadAll();
    scheduleFixedHeaders();
  }catch(e){id("auth-error").textContent=e.message}
  finally{for(const key of buttons)id(key).disabled=false}
}
function selectAdmin(show){
  id("auth-error").textContent="";
  id("auth").reset();
  id("choices").hidden=show;
  id("back").hidden=id("auth").hidden=!show;
  id("repeat-field").hidden=!setup;
  id("repeat").required=setup;
  id("auth-title").textContent=show?(setup?"Tạo mật khẩu quản trị":"Quản trị viên"):"Chọn chế độ truy cập";
  id("auth-intro").textContent=show?(setup?"Dùng ít nhất 10 ký tự. Mật khẩu này sẽ bảo vệ cài đặt của ứng dụng.":"Nhập mật khẩu để tiếp tục."):"Mở báo cáo trên máy tính này.";
  id("sign").textContent=setup?"Tạo mật khẩu":"Đăng nhập";
  if(show)id("pass").focus();
}
id("admin").onclick=async()=>{
  try{setup=!(await native("status")).setup;selectAdmin(true)}
  catch(e){id("auth-error").textContent=e.message}
};
id("back").onclick=()=>selectAdmin(false);
id("view").onclick=()=>enter("view");
id("auth").onsubmit=event=>{
  event.preventDefault();
  if(setup&&id("pass").value!==id("repeat").value){id("auth-error").textContent="Hai mật khẩu không khớp.";return}
  enter(setup?"setup":"login",id("pass").value);
};
id("logout-btn").onclick=()=>native("logout").catch(e=>alert(e.message));
id("manage-users").onclick=()=>{id("change-error").textContent="";id("change-dialog").showModal()};
id("change-dialog").onclose=()=>id("password-change").reset();
id("cancel-change").onclick=()=>id("change-dialog").close();
id("password-change").onsubmit=async event=>{
  event.preventDefault();
  try{
    if(id("next").value!==id("verify").value)throw Error("Hai mật khẩu không khớp.");
    await native("change",{old:id("old").value,password:id("next").value});
    id("change-dialog").close();
    id("load-state").textContent="Đã đổi mật khẩu.";
  }catch(e){id("change-error").textContent=e.message}
};
