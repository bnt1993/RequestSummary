using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using ExcelDataReader;

namespace RequestSummary;

record Settings(byte[] Salt, byte[] Hash, string FilePath);
sealed class LocalData(string directory)
{
    readonly string config = Path.Combine(directory, "settings.json");
    public bool IsSetup => File.Exists(config);
    public bool Admin { get; private set; }
    public bool SignedIn { get; private set; }
    public string Source => IsSetup ? ReadSettings().FilePath : "";
    Settings ReadSettings() => JsonSerializer.Deserialize<Settings>(File.ReadAllText(config))
        ?? throw new InvalidDataException("Cấu hình không hợp lệ.");
    void Save(Settings data, bool replace)
    {
        Directory.CreateDirectory(directory);
        var tmp = config + "." + Guid.NewGuid().ToString("N");
        try {
            File.WriteAllText(tmp, JsonSerializer.Serialize(data));
            File.Move(tmp, config, replace);
        } finally { if (File.Exists(tmp)) File.Delete(tmp); }
    }
    static byte[] Derive(string password, byte[] salt) =>
        Rfc2898DeriveBytes.Pbkdf2(password, salt, 600000, HashAlgorithmName.SHA256, 32);
    static Settings Create(string password, string path)
    {
        if (password.Length < 10 || password.Trim().Length == 0)
            throw new ArgumentException("Mật khẩu cần ít nhất 10 ký tự.");
        var salt = RandomNumberGenerator.GetBytes(16);
        return new(salt, Derive(password, salt), path);
    }
    static void Check(Settings cfg, string password)
    {
        if (!CryptographicOperations.FixedTimeEquals(Derive(password, cfg.Salt), cfg.Hash))
            throw new UnauthorizedAccessException("Mật khẩu không đúng.");
    }
    public void SignIn(string action, string password)
    {
        SignedIn = Admin = false;
        switch (action)
        {
            case "view": break;
            case "setup":
                if (IsSetup) throw new InvalidOperationException("Đã có mật khẩu quản trị.");
                Save(Create(password, ""), false);
                Admin = true;
                break;
            case "login":
                Check(ReadSettings(), password);
                Admin = true;
                break;
            default: throw new InvalidOperationException();
        }
        SignedIn = true;
    }
    public void SignOut() => SignedIn = Admin = false;
    public void RequireAdmin()
    {
        if (!Admin) throw new UnauthorizedAccessException("Cần quyền quản trị.");
    }
    public void ChangePassword(string oldPassword, string password)
    {
        RequireAdmin();
        var current = ReadSettings();
        Check(current, oldPassword);
        Save(Create(password, current.FilePath), true);
    }
    public void SetSource(string path)
    {
        RequireAdmin();
        Save(ReadSettings() with { FilePath = path }, true);
    }
    public static object Workbook(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
            throw new InvalidOperationException("Chưa chọn file Excel. Vào Quản trị viên → Chọn Excel để thiết lập.");
        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Chỉ hỗ trợ file Excel .xlsx.");
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        var modified = File.GetLastWriteTime(path);
        using var reader = ExcelReaderFactory.CreateOpenXmlReader(file);
        var sheets = new Dictionary<string,List<object?[]>>();
        string[] required = ["PO", "GR", "Request"];
        do {
            var name = required.FirstOrDefault(x => x.Equals(reader.Name.Trim(), StringComparison.OrdinalIgnoreCase));
            if (name == null) continue;
            if (!sheets.TryAdd(name, new())) throw new InvalidDataException("Sheet trùng tên: " + name);
            var rows = sheets[name];
            while (reader.Read()) {
                var n = reader.FieldCount;
                while (n > 0 && reader.IsDBNull(n-1)) n--;
                if (n == 0) continue;
                var cells = new object?[n];
                for (int i = 0; i < n; i++) {
                    var value = reader.GetValue(i);
                    cells[i] = value switch {
                        DateTime dt => dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                        TimeSpan t => t.ToString(),
                        string s => s.Trim(),
                        null => "",
                        _ => value
                    };
                }
                if (cells.Any(c => c is not string s || s.Length != 0)) rows.Add(cells);
            }
        } while (reader.NextResult());
        foreach (var name in required) {
            if (!sheets.TryGetValue(name, out var rows) || rows.Count == 0)
                throw new InvalidDataException("Thiếu sheet hoặc sheet trống: " + name);
        }
        if (File.GetLastWriteTime(path) != modified)
            throw new IOException("Excel vừa thay đổi, hãy làm mới lại.");
        return new { name = Path.GetFileName(path), updated = modified.ToString("dd/MM/yyyy HH:mm"), sheets };
    }
}
