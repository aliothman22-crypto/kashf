using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace DebtCore;

/// <summary>دوال نصية وتحويل القيم (مطابقة لدوال البرنامج الأصلي بلغة بايثون).</summary>
public static class Text
{
    static readonly Dictionary<char, char> ArDigits = BuildDigits();

    static Dictionary<char, char> BuildDigits()
    {
        var map = new Dictionary<char, char>();
        string arabic = "٠١٢٣٤٥٦٧٨٩";
        string persian = "۰۱۲۳۴۵۶۷۸۹";
        for (int i = 0; i < 10; i++)
        {
            map[arabic[i]] = (char)('0' + i);
            map[persian[i]] = (char)('0' + i);
        }
        return map;
    }

    public static string TranslateDigits(string s)
    {
        var sb = new StringBuilder(s.Length);
        foreach (char c in s) sb.Append(ArDigits.TryGetValue(c, out var d) ? d : c);
        return sb.ToString();
    }

    /// <summary>توحيد النص العربي/الكردي للمقارنة (مثل norm في البرنامج).</summary>
    public static string Norm(object value)
    {
        if (value == null) return "";
        string s = TranslateDigits(PyStr(value));
        s = s.Replace("ـ", "");
        s = Regex.Replace(s, "[إأآٱ]", "ا");
        s = s.Replace("ة", "ه").Replace("ى", "ي").Replace("ی", "ي");
        s = s.Replace("ک", "ك").Replace("ە", "ه").Replace("ۆ", "و").Replace("ێ", "ي");
        s = Regex.Replace(s, "[ً-ْ]", "");
        s = Regex.Replace(s, @"\s+", " ").Trim();
        return s.ToLowerInvariant();
    }

    /// <summary>تحويل إلى رقم (null إذا لم يُعثر على رقم).</summary>
    public static double? ToNumber(object v)
    {
        if (v == null) return null;
        if (v is double d) return d;
        if (v is int i) return i;
        if (v is long l) return l;
        if (v is decimal m) return (double)m;
        string s = TranslateDigits(PyStr(v)).Replace("٬", ",").Replace("٫", ".");
        s = s.Replace(",", "").Replace(" ", "").Replace("\n", "");
        bool neg = s.StartsWith("(") && s.EndsWith(")");
        s = s.Trim('(', ')');
        var m2 = Regex.Match(s, @"-?\d+(\.\d+)?");
        if (!m2.Success) return null;
        double n = double.Parse(m2.Value, CultureInfo.InvariantCulture);
        return neg ? -n : n;
    }

    /// <summary>تحويل إلى تاريخ (بدون وقت). يعيد null إن تعذر.</summary>
    public static DateTime? ToDate(object v)
    {
        if (v == null) return null;
        if (v is DateTime dtv) return dtv.Date;
        if (v is string str && str == "") return null;
        string s = TranslateDigits(PyStr(v)).Trim();
        var patterns = new (string pat, bool ymd)[] {
            (@"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", true),
            (@"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", false),
        };
        foreach (var (pat, ymd) in patterns)
        {
            var m = Regex.Match(s, pat);
            if (!m.Success) continue;
            int a = int.Parse(m.Groups[1].Value), b = int.Parse(m.Groups[2].Value), c = int.Parse(m.Groups[3].Value);
            if (ymd)
            {
                if (TryDate(a, b, c, out var r)) return r;
                return null;
            }
            if (TryDate(c, b, a, out var r1)) return r1;
            if (TryDate(c, a, b, out var r2)) return r2;   // ربما الشهر أولاً
            return null;
        }
        return null;
    }

    static bool TryDate(int y, int m, int d, out DateTime result)
    {
        try { result = new DateTime(y, m, d); return true; }
        catch (ArgumentOutOfRangeException) { result = default; return false; }
    }

    /// <summary>تنسيق القيمة كما تطبعها بايثون str() لتطابق مفتاح التكرار القديم.</summary>
    public static string PyStr(object v)
    {
        switch (v)
        {
            case null: return "None";
            case string s: return s;
            case DateTime dt: return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            case double d: return PyFloat(d);
            case bool b: return b ? "True" : "False";
            default: return Convert.ToString(v, CultureInfo.InvariantCulture) ?? "";
        }
    }

    /// <summary>repr للعدد العشري كما في بايثون str(): 418200.0 ، 1234.5 ، 0.0</summary>
    public static string PyFloat(double d)
    {
        if (Math.Floor(d) == d && Math.Abs(d) < 1e15) return ((long)d).ToString(CultureInfo.InvariantCulture) + ".0";
        return d.ToString("R", CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// قيمة مبلغ كما تظهر داخل مفتاح التسديد القديم في بايثون.
    /// البرنامج يكتب "x or 0" فتصبح القيمة الصفرية عدداً صحيحاً 0، وغير الصفرية عدداً عشرياً.
    /// </summary>
    public static string PyNum(double d) => d == 0 ? "0" : PyFloat(d);

    /// <summary>قيمة "صادقة" كما في بايثون (تُعتبر الأصفار والنصوص الفارغة و None خاطئة).</summary>
    public static bool Truthy(object v)
    {
        if (v == null) return false;
        if (v is string s) return s.Length > 0;
        if (v is double d) return d != 0;
        return true;
    }

    public static string SafeFileName(string name)
    {
        string n = Regex.Replace(name ?? "", "[\\\\/:*?\"<>|\\n\\r\\t]", "-").Trim(' ', '.');
        if (n.Length > 120) n = n.Substring(0, 120);
        return n.Length == 0 ? "بدون_اسم" : n;
    }

    public static string Reverse(string s)
    {
        var arr = s.ToCharArray();
        Array.Reverse(arr);
        return new string(arr);
    }
}
