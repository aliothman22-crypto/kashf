using System.Data.Common;
using System.Data.OleDb;
using DebtCore;

namespace KashfApp;

static class Program
{
    [STAThread]
    static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}

/// <summary>إعدادات مسارات البرنامج وقاعدة Access (تُكتب بجانب الملف التنفيذي).</summary>
static class Paths
{
    public static string AppDir => AppContext.BaseDirectory;
    public static string Config => Path.Combine(AppDir, "إعدادات.json");
    public static string DefaultOutput => Path.Combine(AppDir, "الإخراج");
    public static string DefaultDb => Path.Combine(AppDir, "قاعدة_المديونية.accdb");
}

/// <summary>اتصال Access عبر OLE DB (يتطلب Microsoft Access Database Engine).</summary>
static class AccessDb
{
    public static DbConnection Open(string path) =>
        new OleDbConnection($"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={path};Persist Security Info=False;");

    /// <summary>إن لم تكن القاعدة موجودة تُنسخ من القالب المضمّن في البرنامج.</summary>
    public static void EnsureCreated(string path, Action<string> log)
    {
        if (File.Exists(path)) return;
        using var src = typeof(Program).Assembly.GetManifestResourceStream("template.accdb")
            ?? throw new FileNotFoundException("قالب قاعدة البيانات غير موجود داخل البرنامج");
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        using var dst = File.Create(path);
        src.CopyTo(dst);
        log($"تم إنشاء قاعدة البيانات من القالب: {path}");
    }
}
