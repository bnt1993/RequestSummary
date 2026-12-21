using System.Security.Cryptography;
using System.Text.Json;

namespace RequestSummary;

record Settings(byte[] Salt, byte[] Hash, string FilePath);
sealed class LocalData(string directory)
{
    readonly string config = Path.Combine(directory, "settings.json");
    public bool IsSetup => File.Exists(config);
    public bool Admin { get; private set; }
    public bool SignedIn { get; private set; }
    public string LegacyPath { get { RequireAdmin(); return ReadSettings().FilePath; } }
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
}
