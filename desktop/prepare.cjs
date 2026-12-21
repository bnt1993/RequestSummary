const fs=require("node:fs");
const read=name=>fs.readFileSync(name,"utf8").replace(/\r\n/g,"\n");
let html=read("../Report.html");
function splice(first,end,replacement){
  const a=html.indexOf(first),b=html.indexOf(end,a+first.length);
  if(a<0||b<0)throw Error("Missing anchor "+first+" / "+end);
  html=html.slice(0,a)+replacement+"\n"+html.slice(b);
}
splice('<div class="auth-screen"', '<div class="page">',read("gate.html"));
splice('<dialog id="users-dialog"',"<script>","");
splice("async function loadAll()", "function colName(", read("desktop.js"));
splice('id("upload-btn").addEventListener','id("workbook-file").addEventListener','id("upload-btn").onclick=openSources;');
html=html.replace(/^.*id\("workbook-file"\).addEventListener.*$/m,"").replace(/<input id="workbook-file"[^>]*>/,"");
splice("async function authResponse(", 'if(typeof document.createTreeWalker',read("auth.js"));
splice('id("setup-form").addEventListener',"window.POGR=", "");
html=html.replace("initializeAuth();","")
  .replace('  "Chọn Excel":"Choose Excel",','  "Nguồn dữ liệu":"Data sources",')
  .replace('data-permission="upload">Chọn Excel','data-permission="upload">Nguồn dữ liệu')
  .replace('user.username+" · "+translateLabel','translateLabel')
  .replace('data-permission="manage">Tài khoản','data-permission="manage">Đổi mật khẩu')
  .replace('<nav class="report-tabs"', '<div id="source-warning" role="alert" hidden></div><nav class="report-tabs"')
  .replace('requestId("reload").addEventListener("click",loadRequestFile)','requestId("reload").addEventListener("click",loadAll)')
  .replace('<meta charset="utf-8">', '<meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data: blob:; style-src \'unsafe-inline\'; script-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">');
if(/fetch\(|\/api\/|workbook-file|initializeAuth|setup-form/.test(html))throw Error("Stale server code");
new Function(html.split("<script>")[1].split("</script>")[0]);
fs.writeFileSync("app.html",html);
