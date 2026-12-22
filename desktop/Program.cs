using System.Reflection;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace RequestSummary;

static class Program
{
    [STAThread]
    static int Main(string[] args)
    {
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        ApplicationConfiguration.Initialize();
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        bool test = args.Contains("--self-test");
        string data = test ? Directory.CreateTempSubdirectory().FullName :
            Path.Combine(AppContext.BaseDirectory, "Data");
        try {
            using var mutex = new Mutex(true, @"Local\RequestSummary-" +
                Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(data.ToUpperInvariant()))), out var first);
            if (!first) { MessageBox.Show("Request Summary đang mở."); return 0; }
            using var window = new MainWindow(data, test);
            Application.Run(window);
            if (window.Failure != null) throw new Exception("Application error",window.Failure);
            return 0;
        } catch (Exception ex) {
            if (test) SelfTest.Log(ex.ToString());
            else MessageBox.Show("Không thể khởi động. Kiểm tra Microsoft Edge WebView2 Runtime và quyền ghi thư mục.\n\n"+ex.Message, "Request Summary");
            return 1;
        } finally {
            if (test) try { Directory.Delete(data,true); } catch (IOException) {}
        }
    }
}

sealed class MainWindow : Form
{
    readonly WebView2 browser = new() { Dock = DockStyle.Fill };
    readonly LocalData data;
    readonly bool test;
    readonly string workspace;
    bool busy, initialized;
    string html = "";
    readonly ReportStore store;
    Dictionary<string,Source>? draft;
    ImportBatch? candidate;
    public Exception? Failure;
    public MainWindow(string directory, bool testing)
    {
        Text = "Request Summary";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new(880,620);
        Size = new(1380,880);
        WindowState = FormWindowState.Maximized;
        Controls.Add(browser);
        data = new LocalData(directory);
        store = new ReportStore(directory,data);
        test = testing;
        workspace = directory;
        Shown += Start;
    }
    async void Start(object? sender, EventArgs args)
    {
        try {
            if (test) SelfTest.Prepare(workspace, data);
            var profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "BNT Works", "RequestSummary", test ? "TestWebView" : "WebView");
            var env = await CoreWebView2Environment.CreateAsync(null, profile);
            await browser.EnsureCoreWebView2Async(env);
            var web = browser.CoreWebView2;
            web.Settings.AreDevToolsEnabled = false;
            web.Settings.AreDefaultContextMenusEnabled = false;
            web.Settings.AreBrowserAcceleratorKeysEnabled = false;
            web.Settings.IsPasswordAutosaveEnabled = false;
            web.Settings.IsGeneralAutofillEnabled = false;
            web.Settings.AreHostObjectsAllowed = false;
            web.Settings.IsStatusBarEnabled = false;
            browser.AllowExternalDrop = false;
            web.NewWindowRequested += (_,e) => e.Handled = true;
            web.PermissionRequested += (_,e) => e.State = CoreWebView2PermissionState.Deny;
            web.NavigationStarting += (_,e) => { if (initialized) e.Cancel = true; initialized=true; };
            web.DownloadStarting += (_,e) => {
                if (!data.Admin || !e.DownloadOperation.Uri.StartsWith("blob:")) { e.Cancel = true; return; }
                using var picker = new SaveFileDialog { Filter="Excel (*.xlsx)|*.xlsx", DefaultExt="xlsx",
                    FileName=Path.GetFileName(e.ResultFilePath), AddExtension=true };
                if (picker.ShowDialog(this) != DialogResult.OK) e.Cancel = true;
                else { e.ResultFilePath=picker.FileName; e.Handled=true; }
            };
            web.WebMessageReceived += MessageReceived;
            using var reader = new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream("app.html")!);
            html=reader.ReadToEnd();
            web.NavigateToString(html);
            if (test) { await SelfTest.Exercise(web,workspace); Close(); }
        } catch(Exception ex) { Failure=ex; Close(); }
    }
    async void MessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        var web = browser.CoreWebView2;
        if (e.Source != "about:blank") return;
        using var doc = JsonDocument.Parse(e.WebMessageAsJson);
        var msg = doc.RootElement;
        var id = msg.GetProperty("id").GetInt32();
        if (busy) { web.PostWebMessageAsJson(JsonSerializer.Serialize(new { id, error="Đang xử lý. Vui lòng thử lại." })); return; }
        busy = true;
        try {
            var action = msg.GetProperty("action").GetString()!;
            string Value(string key) => msg.TryGetProperty(key, out var v) ? v.GetString() ?? "" : "";
            object result = true;
            switch (action) {
                case "status": result = new { setup = data.IsSetup }; break;
                case "login": case "view": case "setup":
                    draft = null; candidate = null;
                    var password = Value("password");
                    await Task.Run(() => data.SignIn(action, password));
                    result = new { admin = data.Admin };
                    break;
                case "logout":
                    draft=null; candidate=null;
                    data.SignOut();
                    initialized=false;
                    web.NavigateToString(html);
                    return;
                case "change":
                    var old = Value("old");
                    var next = Value("password");
                    await Task.Run(() => data.ChangePassword(old, next));
                    break;
                case "sources":
                    data.RequireAdmin();
                    candidate = null;
                    draft = await Task.Run(store.Sources);
                    result = new { sources=draft, location=store.Location };
                    break;
                case "me56":{
                    data.RequireAdmin();
                    if(draft==null)throw new InvalidOperationException("Cần chọn lại nguồn.");
                    candidate=null;
                    if(Value("clear")=="yes"){draft.Remove("ME56");result=true;break;}
                    string txtPath;
                    if(test)txtPath=Path.Combine(workspace,"ME56.txt");
                    else{
                        using var meDialog=new OpenFileDialog{Filter="ME56 (*.txt)|*.txt",Title="Chọn file xuất từ ME56"};
                        if(meDialog.ShowDialog(this)!=DialogResult.OK){result=false;break;}
                        txtPath=meDialog.FileName;
                    }
                    result=draft["ME56"]=await Task.Run(()=>Me56.Inspect(txtPath));
                    break;
                }
                case "append":
                case "remove":
                case "folder":
                case "pick":
                    data.RequireAdmin();
                    var kind = Value("kind");
                    if(draft==null || !ExcelSources.Kinds.Contains(kind))throw new InvalidOperationException("Chưa chọn nguồn.");
                    candidate = null;
                    string path;
                    if(action=="folder"){

                        if(test)path=Path.Combine(workspace,kind);
                        else{
                            using var folder=new FolderBrowserDialog { Description="Chọn thư mục "+kind,UseDescriptionForTitle=true,ShowNewFolderButton=false };
                            if(folder.ShowDialog(this)!=DialogResult.OK){result=false;break;}
                            path=folder.SelectedPath;
                        }
                        result=draft[kind]=await Task.Run(()=>ExcelSources.InspectFolder(path,kind));
                        break;
                    }
                    var prior=draft[kind];
                    string[] chosen;
                    if(action=="remove"){
                        var index=msg.GetProperty("index").GetInt32();
                        if(prior.Selected==null||index<0||index>=prior.Selected.Length)throw new InvalidOperationException("Danh sách đã thay đổi.");
                        chosen=prior.Selected.Where((_,i)=>i!=index).ToArray();
                    }else{
                        if(test) chosen=kind=="PO"?[SelfTest.FileFor(workspace,kind)]:
                            Directory.GetFiles(Path.Combine(workspace,kind),"*.xlsx").Where(p=>!Path.GetFileName(p).StartsWith("~$")).OrderBy(p=>p).ToArray();
                        else {
                            using var picker=new OpenFileDialog { Filter="Excel (*.xlsx)|*.xlsx", Multiselect=true, Title="Chọn các file "+kind+" (Ctrl hoặc Shift)" };
                            if(picker.ShowDialog(this)!=DialogResult.OK){result=false;break;}
                            chosen=picker.FileNames;
                        }
                        if(action=="append"){
                            if(prior.Files!=null&&prior.Selected==null)throw new InvalidOperationException("Đang dùng thư mục.");
                            chosen=(prior.Selected??new[]{prior.Path}).Concat(chosen).ToArray();
                        }
                    }
                    result=draft[kind]=await Task.Run(()=>ExcelSources.SelectFiles(chosen,kind));
                    break;
                case "stage":
                    data.RequireAdmin();
                    candidate = null;
                    if(draft==null)throw new InvalidOperationException("Cần chọn lại nguồn.");
                    var choices = msg.GetProperty("choices").Deserialize<Dictionary<string,string>>()!;
                    candidate = await Task.Run(() => ExcelSources.Stage(draft,choices,store.Prior()));
                    result = candidate.Payload;
                    break;
                case "commit":
                    data.RequireAdmin();
                    var batch=candidate ?? throw new InvalidOperationException("Chưa có dữ liệu đối chiếu.");
                    candidate = null;
                    await Task.Run(()=>AutoPO.Commit(batch,store,msg.GetProperty("mapping")));
                    draft=null;
                    break;
                case "discard":
                    data.RequireAdmin();
                    candidate=null; draft=null;
                    break;
                case "read":
                    result = await Task.Run(store.Read);
                    break;
                default: throw new InvalidOperationException("Thao tác không hợp lệ.");
            }
            var json = await Task.Run(() => JsonSerializer.Serialize(new { id, result }));
            if (!IsDisposed) web.PostWebMessageAsJson(json);
        } catch(Exception ex) {
            if (!IsDisposed) web.PostWebMessageAsJson(JsonSerializer.Serialize(new { id, error=ex.Message }));
        } finally { busy=false; }
    }
}
