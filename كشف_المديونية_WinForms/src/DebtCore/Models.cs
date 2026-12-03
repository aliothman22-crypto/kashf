using System.Text.Json;
using System.Text.Json.Serialization;

namespace DebtCore;

/// <summary>سطر من كشف المديونية (قائمة/سند).</summary>
public class Debt
{
    public object Invoice;          // رقم السند كما ورد في الملف
    public string Type;
    public string Customer;
    public DateTime? Date;
    public DateTime? Due;
    public double? Days;
    public double Value;
    public double Returns;
    public double Paid;
    public double Remaining;
    public object Note;

    public int? InvoiceNumber => Text.ToNumber(Invoice) is double d ? (int?)(int)d : null;
}

/// <summary>تسديد أو خصم مقروء من ملف PDF أو Excel.</summary>
public class Payment
{
    public string Id;               // المعرف (مفتاح التكرار)
    public DateTime? Imported;      // تاريخ الإدخال
    public DateTime? Date;
    public int? Invoice;            // رقم القائمة
    public string Customer = "";
    public string Receipt = "";
    public double Paid;
    public double Discount;
    public string Note = "";
    public string Source = "";
    public string Method = "";
    public string RowKey = "";
    public bool Counted;            // يُحتسب على الرصيد (بعد تاريخ الكشف)
    public string Reason;           // سبب عدم المطابقة (للتسديدات غير المطابقة)
}

/// <summary>إعدادات قراءة PDF وحد أدنى للمبالغ.</summary>
public class AppConfig
{
    [JsonPropertyName("pdf_columns")]
    public Dictionary<string, List<string>> PdfColumns { get; set; } = DefaultPdfColumns();

    [JsonPropertyName("min_amount")]
    public double MinAmount { get; set; } = 1000;

    public static Dictionary<string, List<string>> DefaultPdfColumns() => new()
    {
        ["invoice"] = new() { "رقم السند", "رقم القائمة", "رقم القائمه", "القائمة", "القائمه",
                              "رقم الفاتورة", "رقم الفاتوره", "الفاتورة", "فاتورة", "سند", "invoice" },
        ["paid"] = new() { "المبلغ المسدد", "المسدد", "مبلغ التسديد", "التسديد", "تسديد",
                           "الواصل", "واصل", "المقبوض", "مقبوض", "دفعة", "الدفعة", "المبلغ", "paid", "amount" },
        ["discount"] = new() { "الخصم", "خصم", "مبلغ الخصم", "discount" },
        ["date"] = new() { "تاريخ التسديد", "التاريخ", "تاريخ", "date" },
        ["receipt"] = new() { "رقم الوصل", "رقم الوصل", "الوصل", "وصل", "رقم الإيصال", "ايصال", "receipt" },
        ["customer"] = new() { "العميل", "الزبون", "اسم العميل", "اسم الزبون", "customer" },
        ["note"] = new() { "البيان", "ملاحظات", "الملاحظات", "note" },
    };

    /// <summary>تحميل الإعدادات ودمجها مع الافتراضيات؛ وإنشاء الملف إن لم يوجد (كما في البرنامج الأصلي).</summary>
    public static AppConfig Load(string path)
    {
        var defaults = new AppConfig();
        if (File.Exists(path))
        {
            try
            {
                var cfg = JsonSerializer.Deserialize<AppConfig>(File.ReadAllText(path));
                if (cfg != null)
                {
                    var merged = new AppConfig { MinAmount = cfg.MinAmount == 0 ? defaults.MinAmount : cfg.MinAmount };
                    merged.PdfColumns = AppConfig.DefaultPdfColumns();
                    foreach (var kv in cfg.PdfColumns ?? new()) merged.PdfColumns[kv.Key] = kv.Value;
                    return merged;
                }
            }
            catch (JsonException) { }
        }
        File.WriteAllText(path, JsonSerializer.Serialize(defaults, new JsonSerializerOptions { WriteIndented = true }));
        return defaults;
    }
}
