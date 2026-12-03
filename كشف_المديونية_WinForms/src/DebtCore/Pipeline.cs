using System.Data.Common;
using System.Security.Cryptography;
using System.Text;
using ClosedXML.Excel;

namespace DebtCore;

/// <summary>الخط الرئيسي: قراءة الكشف والتسديدات وتحديث السجل والملفات وقاعدة البيانات (مطابق لـ run() في بايثون).</summary>
public static class Pipeline
{
    public const string LedgerFile = "سجل_التسديدات.xlsx";

    /// <summary>
    /// الإعدادات الاختيارية لقاعدة البيانات.
    /// Open: فتح اتصال (Access عبر OLE DB في التطبيق).  EnsureCreated: إنشاء القاعدة من القالب إن لم تكن موجودة.
    /// </summary>
    public class DbOptions
    {
        public string Path;
        public Func<string, DbConnection> Open;
        public Action<string> EnsureCreated;
    }

    public static string Run(string debtPath, IEnumerable<string> payFiles, string outDir, Action<string> log,
                             string configPath, DbOptions db = null)
    {
        var cfg = AppConfig.Load(configPath);
        var (title, reportDate, debts) = DebtReader.Read(debtPath);
        log($"تم قراءة {debts.Count} قائمة من الكشف ({title}) بتاريخ {reportDate:yyyy-MM-dd}");

        Directory.CreateDirectory(outDir);
        string custDir = Path.Combine(outDir, "ملفات الزبائن");
        Directory.CreateDirectory(custDir);

        var invToCust = new Dictionary<int, string>();
        foreach (var d in debts)
        {
            if (d.InvoiceNumber.HasValue) invToCust[d.InvoiceNumber.Value] = d.Customer;
        }
        var custByNorm = new Dictionary<string, string>();
        foreach (var d in debts) custByNorm[Text.Norm(d.Customer)] = d.Customer;

        // السجل الدائم
        string ledgerPath = Path.Combine(outDir, LedgerFile);
        var ledger = LoadLedger(ledgerPath);
        var ids = new HashSet<string>(ledger.Select(p => p.Id));
        int newCount = 0;
        foreach (var f in payFiles)
        {
            List<Payment> rows;
            try
            {
                rows = PaymentReader.ReadFile(f, cfg, new HashSet<int>(invToCust.Keys));
            }
            catch (Exception e)
            {
                log($"⚠ تعذر قراءة {Path.GetFileName(f)}: {e.Message}");
                continue;
            }
            int added = 0;
            foreach (var p in rows)
            {
                string pid = PaymentId(p);
                if (ids.Contains(pid)) continue;
                ids.Add(pid);
                ledger.Add(new Payment
                {
                    Id = pid, Imported = DateTime.Today, Date = p.Date, Invoice = p.Invoice, Customer = p.Customer,
                    Receipt = p.Receipt, Paid = p.Paid, Discount = p.Discount, Note = p.Note,
                    Source = p.Source, Method = p.Method, RowKey = p.RowKey,
                });
                added++;
            }
            newCount += added;
            log($"{Path.GetFileName(f)}: {rows.Count} سطر مقروء، {added} جديد");
        }
        Writers.SaveLedger(ledgerPath, ledger);

        // قاعدة Access
        if (db != null && !string.IsNullOrEmpty(db.Path))
        {
            try
            {
                db.EnsureCreated?.Invoke(db.Path);
                using var conn = db.Open(db.Path);
                conn.Open();
                DbSync.Run(conn, title, reportDate, debts, ledger, log);
            }
            catch (Exception e)
            {
                log($"⚠ تعذر الحفظ في قاعدة البيانات (ملفات الإكسل حُفظت): {e.Message}");
            }
        }

        // توزيع على الزبائن (مرتبين بالاسم)
        var customers = new Dictionary<string, CustomerBucket>();
        var order = new List<string>();
        foreach (var d in debts.OrderBy(x => x.Customer, StringComparer.Ordinal))
        {
            if (!customers.ContainsKey(d.Customer))
            {
                customers[d.Customer] = new CustomerBucket();
                order.Add(d.Customer);
            }
            customers[d.Customer].Invoices.Add(d);
        }
        var ordered = new Dictionary<string, CustomerBucket>();
        foreach (var c in order) ordered[c] = customers[c];

        var unmatched = new List<Payment>();
        foreach (var p in ledger)
        {
            string cust = null;
            if (p.Invoice.HasValue && invToCust.TryGetValue(p.Invoice.Value, out var c1)) cust = c1;
            if (cust == null && !string.IsNullOrEmpty(p.Customer))
            {
                custByNorm.TryGetValue(Text.Norm(p.Customer), out var c2);
                cust = c2;
                if (cust != null && p.Invoice.HasValue) cust = null;   // رقم قائمة غير موجود في الكشف
            }
            if (cust == null)
            {
                string reason = p.Invoice.HasValue
                    ? "رقم القائمة غير موجود في الكشف الحالي (ربما صُفيت سابقاً)"
                    : "لا يوجد رقم قائمة ولا اسم زبون مطابق";
                unmatched.Add(new Payment
                {
                    Date = p.Date, Imported = p.Imported, Invoice = p.Invoice, Customer = p.Customer,
                    Receipt = p.Receipt, Paid = p.Paid, Discount = p.Discount, Note = p.Note,
                    Source = p.Source, Reason = reason,
                });
                continue;
            }
            var effective = p.Date ?? p.Imported ?? DateTime.Today;
            bool counted = effective.Date > reportDate.Date;
            var q = new Payment
            {
                Date = p.Date, Imported = p.Imported, Invoice = p.Invoice, Customer = p.Customer,
                Receipt = p.Receipt, Paid = p.Paid, Discount = p.Discount, Note = p.Note,
                Source = p.Source, Counted = counted,
            };
            ordered[cust].Payments.Add(q);
            if (counted)
            {
                ordered[cust].NewPaid += p.Paid;
                ordered[cust].NewDisc += p.Discount;
            }
        }

        var files = new Dictionary<string, string>();
        foreach (var kv in ordered)
        {
            string fp = Path.Combine(custDir, Text.SafeFileName(kv.Key) + ".xlsx");
            Writers.WriteCustomerFile(fp, kv.Key, title, reportDate, kv.Value.Invoices, kv.Value.Payments);
            files[kv.Key] = fp;
        }
        log($"تم إنشاء {files.Count} ملف زبون في: {custDir}");

        string summaryPath = Path.Combine(outDir, $"ملخص المديونية {reportDate:dd-MM-yyyy}.xlsx");
        Writers.WriteSummary(summaryPath, title, reportDate, ordered, files, unmatched, newCount);
        log($"ملف الملخص: {summaryPath}");
        if (unmatched.Count > 0)
            log($"⚠ يوجد {unmatched.Count} تسديد غير مطابق — راجع ورقة (تسديدات غير مطابقة) في الملخص");
        return summaryPath;
    }

    /// <summary>مفتاح التسديد: نفس صيغة البرنامج الأصلي (md5 أول 12 حرفاً).</summary>
    public static string PaymentId(Payment p)
    {
        string inv = p.Invoice.HasValue ? p.Invoice.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) : "None";
        string date = p.Date.HasValue ? Text.PyStr(p.Date.Value) : "None";
        string tail = !string.IsNullOrEmpty(p.Receipt) ? p.Receipt : p.RowKey;
        string basis = $"{inv}|{date}|{Text.PyNum(p.Paid)}|{Text.PyNum(p.Discount)}|{tail}";
        var hash = MD5.HashData(Encoding.UTF8.GetBytes(basis));
        return Convert.ToHexString(hash).ToLowerInvariant().Substring(0, 12);
    }

    /// <summary>تحميل السجل الدائم (مطابق لـ load_ledger).</summary>
    public static List<Payment> LoadLedger(string path)
    {
        var items = new List<Payment>();
        if (!File.Exists(path)) return items;
        using var wb = new XLWorkbook(path);
        var ws = wb.Worksheet(1);
        int maxRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        int maxCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
        for (int r = 2; r <= maxRow; r++)
        {
            var row = DebtReader.RowValues(ws, r, Math.Max(maxCol, 11));
            if (!Text.Truthy(row[0])) continue;
            double? inv = Text.ToNumber(row[3]);
            items.Add(new Payment
            {
                Id = Text.PyStr(row[0]),
                Imported = Text.ToDate(row[1]),
                Date = Text.ToDate(row[2]),
                Invoice = inv.HasValue ? (int?)(int)inv.Value : null,
                Customer = Text.Truthy(row[4]) ? Text.PyStr(row[4]) : "",
                Receipt = Text.Truthy(row[5]) ? Text.PyStr(row[5]) : "",
                Paid = Text.ToNumber(row[6]) ?? 0,
                Discount = Text.ToNumber(row[7]) ?? 0,
                Note = Text.Truthy(row[8]) ? Text.PyStr(row[8]) : "",
                Source = Text.Truthy(row[9]) ? Text.PyStr(row[9]) : "",
                Method = Text.Truthy(row[10]) ? Text.PyStr(row[10]) : "",
            });
        }
        return items;
    }
}
