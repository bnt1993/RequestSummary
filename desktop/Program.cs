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
    string? candidate;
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
            if (test) { await SelfTest.Exercise(web); Close(); }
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
                    candidate = null;
                    var password = Value("password");
                    await Task.Run(() => data.SignIn(action, password));
                    result = new { admin = data.Admin };
                    break;
                case "logout":
                    candidate=null;
                    data.SignOut();
                    initialized=false;
                    web.NavigateToString(html);
                    return;
                case "change":
                    var old = Value("old");
                    var next = Value("password");
                    await Task.Run(() => data.ChangePassword(old, next));
                    break;
                case "pick":
                    data.RequireAdmin();
                    candidate = null;
                    string path;
                    if (test) path = Path.Combine(workspace, "Sample.xlsx");
                    else {
                        using var picker = new OpenFileDialog { Filter="Excel (*.xlsx)|*.xlsx", Title="Chọn file có PO, GR và Request" };
                        if (picker.ShowDialog(this) != DialogResult.OK) { result = false; break; }
                        path=picker.FileName;
                    }
                    result = await Task.Run(() => LocalData.Workbook(path));
                    candidate = path;
                    break;
                case "commit":
                    data.RequireAdmin();
                    data.SetSource(candidate ?? throw new InvalidOperationException("Chưa chọn file."));
                    candidate = null;
                    break;
                case "read":
                    if(!data.SignedIn) throw new UnauthorizedAccessException();
                    result = await Task.Run(() => LocalData.Workbook(data.Source));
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
