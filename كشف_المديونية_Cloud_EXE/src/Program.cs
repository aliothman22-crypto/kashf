using System.Diagnostics;
using System.Reflection;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace CloudShell;

static class Program
{
    [STAThread]
    static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new MainWindow());
    }
}

/// <summary>
/// نافذة البرنامج: تعرض واجهة كشف المديونية المضمّنة داخل الملف التنفيذي (بدون موقع ويب).
/// الواجهة تتصل مباشرة بـ Firebase (تسجيل الدخول وقاعدة Firestore) عبر الإنترنت.
/// </summary>
public class MainWindow : Form
{
    const string Host = "app.kashf.example";   // اسم داخلي فقط، لا يحتاج نطاقاً حقيقياً
    readonly WebView2 web = new() { Dock = DockStyle.Fill };

    public MainWindow()
    {
        Text = "كشف المديونية - سحابي - الإصدار " +
               (Application.ProductVersion.Split('+')[0]);
        Width = 1200;
        Height = 800;
        StartPosition = FormStartPosition.CenterScreen;
        Controls.Add(web);
        Load += async (_, _) => await Init();
    }

    async Task Init()
    {
        try
        {
            string baseDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "KashfCloud");
            string webDir = Path.Combine(baseDir, "web");
            ExtractWeb(webDir);

            var env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(baseDir, "WebView2"));
            await web.EnsureCoreWebView2Async(env);
            web.CoreWebView2.SetVirtualHostNameToFolderMapping(
                Host, webDir, CoreWebView2HostResourceAccessKind.Allow);
            web.CoreWebView2.WebMessageReceived += async (_, e) => await OnWebMessage(e.WebMessageAsJson);
            web.CoreWebView2.Navigate($"https://{Host}/index.html");
        }
        catch (Exception e)
        {
            MessageBox.Show(this,
                "تعذر فتح البرنامج.\n\n" +
                "تأكد من تثبيت Microsoft Edge WebView2 Runtime ومن الاتصال بالإنترنت.\n\n" + e.Message,
                "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>
    /// طلب PDF من الواجهة: يختار المستخدم مكان الحفظ ثم يُطبع وضع الطباعة إلى PDF (A4 أفقي، نص حقيقي).
    /// </summary>
    async Task OnWebMessage(string json)
    {
        string action, fileName = "كشف.pdf";
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            action = root.GetProperty("action").GetString();
            if (root.TryGetProperty("fileName", out var f) && !string.IsNullOrWhiteSpace(f.GetString())) fileName = f.GetString();
        }
        catch (JsonException) { return; }
        if (action != "pdf") return;

        bool ok = false;
        try
        {
            using var dlg = new SaveFileDialog
            {
                Title = "حفظ ملف PDF",
                Filter = "PDF|*.pdf",
                FileName = fileName,
                InitialDirectory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads"),
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;

            var settings = web.CoreWebView2.Environment.CreatePrintSettings();
            settings.Orientation = CoreWebView2PrintOrientation.Landscape;
            settings.PageWidth = 8.27;    // A4 بالبوصة (يُقلب أفقياً)
            settings.PageHeight = 11.69;
            settings.MarginTop = settings.MarginBottom = settings.MarginLeft = settings.MarginRight = 0.3;
            settings.ShouldPrintBackgrounds = true;
            settings.ShouldPrintHeaderAndFooter = false;
            ok = await web.CoreWebView2.PrintToPdfAsync(dlg.FileName, settings);

            if (!ok)
            {
                MessageBox.Show(this, "تعذر إنشاء ملف PDF.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (MessageBox.Show(this, "تم حفظ الملف:\n" + dlg.FileName + "\n\nفتح الملف الآن؟", "PDF",
                         MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
            {
                Process.Start(new ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
            }
        }
        catch (Exception e)
        {
            MessageBox.Show(this, "تعذر إنشاء ملف PDF:\n" + e.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            web.CoreWebView2.PostWebMessageAsJson("{\"action\":\"pdfDone\",\"ok\":" + (ok ? "true" : "false") + "}");
        }
    }

    /// <summary>استخراج ملفات الواجهة المضمّنة إلى مجلد البرنامج المحلي (تُحدَّث عند كل تشغيل).</summary>
    static void ExtractWeb(string dir)
    {
        var asm = Assembly.GetExecutingAssembly();
        foreach (var name in asm.GetManifestResourceNames().Where(n => n.StartsWith("web/")))
        {
            string rel = name.Substring(4).Replace('/', Path.DirectorySeparatorChar);
            string path = Path.Combine(dir, rel);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            using var src = asm.GetManifestResourceStream(name)!;
            using var dst = File.Create(path);
            src.CopyTo(dst);
        }
    }
}
