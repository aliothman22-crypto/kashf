using System.Diagnostics;
using DebtCore;

namespace KashfApp;

/// <summary>النافذة الرئيسية: اختيار الملفات والتشغيل وعرض السجل (نفس خطوات البرنامج الأصلي).</summary>
public class MainForm : Form
{
    readonly TextBox txtDebt = new() { ReadOnly = true };
    readonly ListBox lstPay = new() { IntegralHeight = false, Height = 110 };
    readonly TextBox txtOut = new() { ReadOnly = true };
    readonly CheckBox chkDb = new() { Text = "حفظ النتائج في قاعدة Access", Checked = true, AutoSize = true };
    readonly TextBox txtDb = new() { ReadOnly = true };
    readonly Button btnRun = new() { Text = "تشغيل", Height = 44, BackColor = Color.FromArgb(0x1F, 0x4E, 0x78), ForeColor = Color.White };
    readonly TextBox txtLog = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, Font = new Font("Consolas", 9.5f) };
    readonly List<string> payFiles = new();
    bool running;

    public MainForm()
    {
        Text = "كشف المديونية - فصل الزبائن والتسديدات";
        Font = new Font("Arial", 10f);
        RightToLeft = RightToLeft.Yes;
        RightToLeftLayout = true;
        ClientSize = new Size(760, 640);
        MinimumSize = new Size(640, 560);
        StartPosition = FormStartPosition.CenterScreen;

        txtOut.Text = Paths.DefaultOutput;
        txtDb.Text = Paths.DefaultDb;

        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(12), RowCount = 8 };
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // ملف المديونية
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // التسديدات (عنوان + أزرار)
        root.RowStyles.Add(new RowStyle(SizeType.Absolute, 120)); // القائمة
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // مجلد الإخراج
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // قاعدة Access
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));  // زر التشغيل
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); // السجل
        root.RowCount = 7;

        root.Controls.Add(Row("ملف المديونية (Excel):", txtDebt, BrowseDebt("اختيار"), 0), 0, 0);
        root.Controls.Add(PayHeader(), 0, 1);
        root.Controls.Add(lstPay, 0, 2);
        root.Controls.Add(Row("مجلد الإخراج:", txtOut, Browse(txtOut, "اختيار"), 0), 0, 3);
        root.Controls.Add(DbRow(), 0, 4);
        root.Controls.Add(btnRun, 0, 5);
        root.Controls.Add(txtLog, 0, 6);
        Controls.Add(root);

        btnRun.Click += async (_, _) => await RunAsync();
        Shown += (_, _) => Log("جاهز. اختر ملف المديونية وملفات التسديد ثم اضغط تشغيل.");
    }

    // ------------------------------------------------------------ عناصر الواجهة
    Control Row(string label, TextBox box, Button btn, int _)
    {
        var p = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3 };
        p.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        p.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        p.Controls.Add(new Label { Text = label, AutoSize = true, Padding = new Padding(0, 8, 6, 0) }, 0, 0);
        box.Dock = DockStyle.Fill;
        p.Controls.Add(box, 1, 0);
        p.Controls.Add(btn, 2, 0);
        return p;
    }

    Control DbRow()
    {
        var p = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4 };
        p.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        p.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        p.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        chkDb.CheckedChanged += (_, _) => txtDb.Enabled = chkDb.Checked;
        var btnDb = new Button { Text = "اختيار", AutoSize = true };
        btnDb.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog { Filter = "Access|*.accdb;*.mdb", Title = "قاعدة بيانات Access" };
            if (dlg.ShowDialog(this) == DialogResult.OK) txtDb.Text = dlg.FileName;
        };
        p.Controls.Add(chkDb, 0, 0);
        txtDb.Dock = DockStyle.Fill;
        p.Controls.Add(txtDb, 1, 0);
        p.Controls.Add(btnDb, 2, 0);
        return p;
    }

    Control PayHeader()
    {
        var p = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true };
        var add = new Button { Text = "إضافة ملفات تسديد (PDF / Excel)", AutoSize = true };
        var clear = new Button { Text = "مسح القائمة", AutoSize = true };
        add.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog
            {
                Filter = "PDF / Excel|*.pdf;*.xlsx;*.xlsm",
                Title = "ملفات التسديد",
                Multiselect = true,
            };
            if (dlg.ShowDialog(this) != DialogResult.OK) return;
            foreach (var f in dlg.FileNames)
            {
                if (payFiles.Contains(f)) continue;
                payFiles.Add(f);
                lstPay.Items.Add(Path.GetFileName(f));
            }
        };
        clear.Click += (_, _) =>
        {
            payFiles.Clear();
            lstPay.Items.Clear();
        };
        p.Controls.Add(add);
        p.Controls.Add(clear);
        return p;
    }

    Button BrowseDebt(string text)
    {
        var b = new Button { Text = text, AutoSize = true };
        b.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog { Filter = "Excel|*.xlsx;*.xlsm", Title = "ملف المديونية" };
            if (dlg.ShowDialog(this) == DialogResult.OK) txtDebt.Text = dlg.FileName;
        };
        return b;
    }

    Button Browse(TextBox target, string text)
    {
        var b = new Button { Text = text, AutoSize = true };
        b.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog { Description = "مجلد الإخراج", SelectedPath = target.Text };
            if (dlg.ShowDialog(this) == DialogResult.OK) target.Text = dlg.SelectedPath;
        };
        return b;
    }

    void Log(string msg)
    {
        if (InvokeRequired)
        {
            BeginInvoke(() => Log(msg));
            return;
        }
        txtLog.AppendText(msg + Environment.NewLine);
    }

    // ------------------------------------------------------------ التشغيل
    async Task RunAsync()
    {
        if (running) return;
        if (string.IsNullOrWhiteSpace(txtDebt.Text))
        {
            MessageBox.Show(this, "اختر ملف المديونية أولاً.", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        running = true;
        btnRun.Enabled = false;
        txtLog.Clear();

        string debt = txtDebt.Text, outDir = txtOut.Text;
        var pays = payFiles.ToList();
        Pipeline.DbOptions db = chkDb.Checked && !string.IsNullOrWhiteSpace(txtDb.Text)
            ? new Pipeline.DbOptions { Path = txtDb.Text, Open = AccessDb.Open, EnsureCreated = p => AccessDb.EnsureCreated(p, Log) }
            : null;

        try
        {
            string summary = await Task.Run(() => Pipeline.Run(debt, pays, outDir, Log, Paths.Config, db));
            var answer = MessageBox.Show(this, "تم الإنشاء بنجاح. فتح مجلد الإخراج؟", "تم",
                MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (answer == DialogResult.Yes)
                Process.Start(new ProcessStartInfo("explorer.exe", $"\"{Path.GetDirectoryName(summary)}\"") { UseShellExecute = true });
        }
        catch (Exception e)
        {
            Log("خطأ: " + e.Message);
            MessageBox.Show(this, e.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            running = false;
            btnRun.Enabled = true;
        }
    }
}
