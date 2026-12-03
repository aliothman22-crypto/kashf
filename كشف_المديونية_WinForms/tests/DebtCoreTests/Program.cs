using System.Data.Common;
using DebtCore;
using Microsoft.Data.Sqlite;
using System.Linq;

// اختبار المحرك على Linux: يقرأ نفس ملفات الاختبار التي استخدمها البرنامج الأصلي (بايثون)
// ويقارن النتائج. الوسيط الأول: مجلد البيانات، والثاني: مجلد الإخراج.
string data = args[0];
string outRoot = args[1];
int fails = 0;
void Check(bool ok, string what)
{
    Console.WriteLine((ok ? "[OK]   " : "[FAIL] ") + what);
    if (!ok) fails++;
}

// مخطط مطابق لقالب Access (بصيغة SQLite للاختبار فقط: العدّاد وأنواع الأرقام فقط تختلف)
string[] schemaSql =
{
    "CREATE TABLE IF NOT EXISTS [الزبائن] ([رقم الزبون] INTEGER PRIMARY KEY AUTOINCREMENT, [اسم الزبون] TEXT NOT NULL UNIQUE, [ملاحظات] TEXT)",
    "CREATE TABLE IF NOT EXISTS [كشوف المديونية] ([رقم الكشف] INTEGER PRIMARY KEY AUTOINCREMENT, [عنوان الكشف] TEXT NOT NULL, [تاريخ الكشف] TEXT NOT NULL, [تاريخ الاستيراد] TEXT)",
    "CREATE TABLE IF NOT EXISTS [القوائم] ([رقم السند] INTEGER PRIMARY KEY, [رقم الكشف] INTEGER NOT NULL, [رقم الزبون] INTEGER NOT NULL, [النوع] TEXT, [التاريخ] TEXT, [تاريخ الاستحقاق] TEXT, [القيمة] NUMERIC, [المرتجع] NUMERIC, [المسدد حسب الكشف] NUMERIC, [الباقي حسب الكشف] NUMERIC, [البيان] TEXT)",
    "CREATE TABLE IF NOT EXISTS [التسديدات] ([رقم التسديد] INTEGER PRIMARY KEY AUTOINCREMENT, [تاريخ التسديد] TEXT NOT NULL, [رقم السند] INTEGER, [رقم الزبون] INTEGER, [رقم الوصل] TEXT, [المبلغ المسدد] NUMERIC NOT NULL, [الخصم] NUMERIC, [البيان] TEXT, [المصدر] TEXT, [تاريخ الإدخال] TEXT, [مفتاح التكرار] TEXT UNIQUE)",
};

// ---------- 1) قراءة ملف المديونية
var (title, reportDate, debts) = DebtReader.Read(Path.Combine(data, "مديونية_اختبار.xlsx"));
Console.WriteLine($"title={title} date={reportDate:yyyy-MM-dd} rows={debts.Count}");
Check(debts.Count == 4, "عدد القوائم = 4");
Check(reportDate == new DateTime(2026, 11, 22), "تاريخ الكشف = 2026-11-22");
Check(debts.Sum(d => d.Remaining) == 2399950, "مجموع الباقي حسب الكشف = 2399950");
Check(debts.All(d => d.Customer == "GMC كلار - سليمانية - IQ"), "اسم الزبون صحيح");


// ---------- 2) قراءة PDF التسديد
var cfg = AppConfig.Load(Path.Combine(outRoot, "إعدادات.json"));
var known = new HashSet<int>(debts.Select(d => d.InvoiceNumber!.Value));
var pdfRows = PaymentReader.ReadFile(Path.Combine(data, "تسديدات_اختبار.pdf"), cfg, known);
foreach (var p in pdfRows)
    Console.WriteLine($"  PDF: inv={p.Invoice} paid={p.Paid} disc={p.Discount} receipt='{p.Receipt}' date={p.Date:yyyy-MM-dd} method={p.Method}");
Check(pdfRows.Count == 2, "PDF: صفان");
Check(pdfRows.Any(p => p.Invoice == 508 && p.Paid == 418200), "PDF: 508 مع مبلغ 418200");
Check(pdfRows.Any(p => p.Invoice == 616 && p.Paid == 174600), "PDF: 616 مع مبلغ 174600");

// ---------- 3) مقارنة مفاتيح التسديد مع السجل الذي أنشأه بايثون
var pyLedger = Pipeline.LoadLedger(Path.Combine(data, "python_ledger.xlsx"));
var xlsxRows = PaymentReader.ReadXlsx(Path.Combine(data, "تسديدات_اختبار.xlsx"), cfg);
var cIds = xlsxRows.Select(Pipeline.PaymentId).ToList();
var pyIds = pyLedger.Select(p => p.Id).ToList();
Console.WriteLine("  C# ids: " + string.Join(",", cIds) + "   Python ids: " + string.Join(",", pyIds));
Check(cIds.Count == pyIds.Count && cIds.Zip(pyIds).All(z => z.First == z.Second),
      "مفاتيح التسديد مطابقة لمفاتيح بايثون");

// ---------- 4) تشغيل كامل بدون قاعدة بيانات
string out1 = Path.Combine(outRoot, "run_excel");
if (Directory.Exists(out1)) Directory.Delete(out1, true);
string summary = Pipeline.Run(Path.Combine(data, "مديونية_اختبار.xlsx"),
    new[] { Path.Combine(data, "تسديدات_اختبار.xlsx") }, out1,
    s => Console.WriteLine("  LOG " + s), Path.Combine(outRoot, "إعدادات.json"));
Check(File.Exists(summary), "ملف الملخص أُنشئ");
Check(File.Exists(Path.Combine(out1, "ملفات الزبائن", "GMC كلار - سليمانية - IQ.xlsx")), "ملف الزبون أُنشئ");

// ---------- 5) قاعدة البيانات (SQLite بنفس الجمل) عبر خط التشغيل الكامل
string dbFile = Path.Combine(outRoot, "test_db.sqlite");
if (File.Exists(dbFile)) File.Delete(dbFile);

DbConnection Open(string p) => new SqliteConnection("Data Source=" + p);

void Ensure(string p)
{
    using var c = new SqliteConnection("Data Source=" + p);
    c.Open();
    foreach (var sql in schemaSql)
    {
        using var cmd = c.CreateCommand();
        cmd.CommandText = sql;
        cmd.ExecuteNonQuery();
    }
}

int Count(string table)
{
    using var c = new SqliteConnection("Data Source=" + dbFile);
    c.Open();
    using var cmd = c.CreateCommand();
    cmd.CommandText = $"SELECT COUNT(*) FROM [{table}]";
    return Convert.ToInt32(cmd.ExecuteScalar());
}

var dbOpts = new Pipeline.DbOptions { Path = dbFile, Open = Open, EnsureCreated = Ensure };
string out2 = Path.Combine(outRoot, "run_db");
if (Directory.Exists(out2)) Directory.Delete(out2, true);
string cfgPath = Path.Combine(outRoot, "إعدادات.json");
string debtFile = Path.Combine(data, "مديونية_اختبار.xlsx");
string payFile = Path.Combine(data, "تسديدات_اختبار.xlsx");

Pipeline.Run(debtFile, new[] { payFile }, out2, s => Console.WriteLine("  LOG " + s), cfgPath, dbOpts);
Check(Count("الزبائن") == 1 && Count("كشوف المديونية") == 1 && Count("القوائم") == 4 && Count("التسديدات") == 2,
      "تشغيل 1: زبون 1 / كشف 1 / قوائم 4 / تسديدات 2");

Pipeline.Run(debtFile, new[] { payFile }, out2, s => Console.WriteLine("  LOG " + s), cfgPath, dbOpts);
Check(Count("التسديدات") == 2 && Count("القوائم") == 4 && Count("كشوف المديونية") == 1,
      "تشغيل 2 بنفس الملفات: لا تكرار");

Pipeline.Run(debtFile, new[] { payFile, Path.Combine(data, "تسديد_جديد.xlsx") }, out2,
    s => Console.WriteLine("  LOG " + s), cfgPath, dbOpts);
Check(Count("التسديدات") == 3, "تشغيل 3 مع تسديد جديد: 3 تسديدات");

using (var c = new SqliteConnection("Data Source=" + dbFile))
{
    c.Open();
    using var cmd = c.CreateCommand();
    cmd.CommandText = "SELECT [رقم السند],[المبلغ المسدد],[الخصم],[رقم الوصل] FROM [التسديدات] ORDER BY [رقم التسديد]";
    using var rd = cmd.ExecuteReader();
    while (rd.Read()) Console.WriteLine($"  DB pay: {rd[0]} {rd[1]} {rd[2]} {rd[3]}");
}

Console.WriteLine(fails == 0 ? "\nكل الاختبارات نجحت" : $"\nفشل {fails} اختبار");
return fails == 0 ? 0 : 1;
