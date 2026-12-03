using System.Text.RegularExpressions;
using ClosedXML.Excel;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace DebtCore;

/// <summary>قراءة ملف المديونية (Excel بنفس القالب).</summary>
public static class DebtReader
{
    static readonly (string key, string[] names)[] TemplateHeaders =
    {
        ("invoice", new[] { "رقم السند" }),
        ("type", new[] { "النوع" }),
        ("customer", new[] { "العميل", "الزبون" }),
        ("date", new[] { "التاريخ" }),
        ("due", new[] { "تاريخ الإستحقاق", "تاريخ الاستحقاق" }),
        ("days", new[] { "عدد الأيام المتبقية", "عدد الايام المتبقية" }),
        ("value", new[] { "القيمة" }),
        ("returns", new[] { "مرتجع", "المرتجع" }),
        ("paid", new[] { "المسدد" }),
        ("remaining", new[] { "الباقي" }),
        ("note", new[] { "البيان" }),
    };

    public static (string Title, DateTime ReportDate, List<Debt> Rows) Read(string path)
    {
        using var wb = new XLWorkbook(path);
        var ws = wb.Worksheet(1);
        int maxRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        int maxCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;

        int headerRow = 0;
        Dictionary<string, int> colmap = null;
        for (int r = 1; r <= Math.Min(maxRow, 15); r++)
        {
            var vals = RowValues(ws, r, maxCol).Select(v => Text.Norm(v)).ToArray();
            var found = new Dictionary<string, int>();
            foreach (var (key, names) in TemplateHeaders)
            {
                for (int i = 0; i < vals.Length; i++)
                {
                    if (vals[i].Length > 0 && names.Any(n => Text.Norm(n) == vals[i]))
                    {
                        found[key] = i;
                        break;
                    }
                }
            }
            if (found.ContainsKey("invoice") && found.ContainsKey("customer"))
            {
                headerRow = r;
                colmap = found;
                break;
            }
        }
        if (colmap == null)
            throw new InvalidDataException("لم يتم العثور على صف العناوين (رقم السند / العميل) في ملف المديونية.");

        object t1 = ws.Cell(1, 1).IsEmpty() ? null : CellValue(ws.Cell(1, 1));
        string title = (t1 == null ? "" : Text.PyStr(t1)).Trim();
        var reportDate = Text.ToDate(title)
                         ?? Text.ToDate(Path.GetFileName(path))
                         ?? DateTime.Today;

        var rows = new List<Debt>();
        for (int r = headerRow + 1; r <= maxRow; r++)
        {
            var row = RowValues(ws, r, maxCol);
            object G(string k) => colmap.TryGetValue(k, out var c) && c < row.Length ? row[c] : null;
            if (IsBlank(G("customer")) && IsBlank(G("invoice"))) continue;
            rows.Add(new Debt
            {
                Invoice = G("invoice"),
                Type = Text.PyStr(G("type") ?? ""),
                Customer = Text.Truthy(G("customer")) ? Text.PyStr(G("customer")).Trim() : "",
                Date = Text.ToDate(G("date")),
                Due = Text.ToDate(G("due")),
                Days = Text.ToNumber(G("days")),
                Value = Text.ToNumber(G("value")) ?? 0,
                Returns = Text.ToNumber(G("returns")) ?? 0,
                Paid = Text.ToNumber(G("paid")) ?? 0,
                Remaining = Text.ToNumber(G("remaining")) ?? 0,
                Note = G("note"),
            });
        }
        return (title, reportDate, rows);
    }

    static bool IsBlank(object v) => v == null || (v is string s && s == "");

    internal static object[] RowValues(IXLWorksheet ws, int r, int maxCol)
    {
        var arr = new object[maxCol];
        for (int c = 1; c <= maxCol; c++) arr[c - 1] = CellValue(ws.Cell(r, c));
        return arr;
    }

    /// <summary>قيمة الخلية كما يعيدها openpyxl في بايثون (عدد صحيح إن كان صحيحاً).</summary>
    internal static object CellValue(IXLCell cell)
    {
        if (cell.IsEmpty()) return null;
        var v = cell.Value;
        if (v.Type == XLDataType.DateTime) return v.GetDateTime();
        if (v.Type == XLDataType.Number)
        {
            double d = v.GetNumber();
            if (Math.Floor(d) == d && Math.Abs(d) < 1e15) return (long)d;
            return d;
        }
        if (v.Type == XLDataType.Boolean) return v.GetBoolean();
        if (v.Type == XLDataType.Text) return v.GetText();
        return null;
    }
}

/// <summary>قراءة ملفات التسديد (PDF أو Excel) وتحويلها إلى سطور تسديد.</summary>
public static class PaymentReader
{
    public static List<Payment> ReadFile(string path, AppConfig cfg, HashSet<int> knownInvoices)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext == ".pdf") return ReadPdf(path, cfg, knownInvoices);
        if (ext == ".xlsx" || ext == ".xlsm") return ReadXlsx(path, cfg);
        throw new NotSupportedException("نوع ملف غير مدعوم: " + path);
    }

    // ------------------------------------------------------------ Excel
    public static List<Payment> ReadXlsx(string path, AppConfig cfg)
    {
        var rows = new List<Payment>();
        using var wb = new XLWorkbook(path);
        foreach (var ws in wb.Worksheets)
        {
            int maxRow = ws.LastRowUsed()?.RowNumber() ?? 0;
            int maxCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
            var table = new List<object[]>();
            for (int r = 1; r <= maxRow; r++)
            {
                var row = DebtReader.RowValues(ws, r, maxCol);
                for (int i = 0; i < row.Length; i++) row[i] ??= "";
                table.Add(row);
            }
            foreach (var p in RowsFromTable(table, cfg, path, ws.Name))
            {
                p.Source = $"{Path.GetFileName(path)} / {ws.Name}";
                rows.Add(p);
            }
        }
        return rows;
    }

    // ------------------------------------------------------------ جدول
    internal static string MatchHeader(object cell, AppConfig cfg)
    {
        string c = Text.Norm(cell ?? "");
        if (c.Length == 0) return null;
        string crev = Text.Reverse(c);
        string best = null;
        int bestLen = 0;
        foreach (var kv in cfg.PdfColumns)
        {
            foreach (var w in kv.Value)
            {
                string nw = Text.Norm(w);
                if (nw.Length > 0 && (c.Contains(nw) || crev.Contains(nw)) && nw.Length > bestLen)
                {
                    best = kv.Key;
                    bestLen = nw.Length;
                }
            }
        }
        return best;
    }

    /// <summary>مطابق لـ _rows_from_table في البرنامج الأصلي.</summary>
    internal static List<Payment> RowsFromTable(IList<object[]> table, AppConfig cfg, string src, string page)
        => RowsFromTable(table, cfg, src, page, false, out _);

    static readonly Regex PureNumber = new(@"^\(?\s*-?\d[\d,]*(\.\d+)?\s*\)?$");

    /// <summary>
    /// strict: في ملفات PDF تُقبل الصفوف فقط إذا كانت خلايا الرقم والمبلغ والخصم أرقاماً صرفة،
    /// وإلا يُعاد ok=false ليُستخدم القراءة النصية (لأن ترتيب الخلايا في PDF غير موثوق).
    /// </summary>
    internal static List<Payment> RowsFromTable(IList<object[]> table, AppConfig cfg, string src, string page,
                                                bool strict, out bool ok)
    {
        ok = true;
        var outRows = new List<Payment>();
        Dictionary<string, int> colmap = null;
        int start = -1;
        for (int i = 0; i < Math.Min(6, table.Count); i++)
        {
            var m = new Dictionary<string, int>();
            for (int j = 0; j < table[i].Length; j++)
            {
                var k = MatchHeader(table[i][j], cfg);
                if (k != null && !m.ContainsKey(k)) m[k] = j;
            }
            if (m.ContainsKey("invoice") && (m.ContainsKey("paid") || m.ContainsKey("discount")))
            {
                colmap = m;
                start = i + 1;
                break;
            }
        }
        if (colmap == null) return outRows;

        string fn = Path.GetFileName(src);
        for (int idx = start; idx < table.Count; idx++)
        {
            var row = table[idx];
            object G(string key) => colmap.TryGetValue(key, out var c) && c < row.Length ? row[c] : null;
            double? inv = Text.ToNumber(G("invoice"));
            double paid = Text.ToNumber(G("paid")) ?? 0;
            double disc = Text.ToNumber(G("discount")) ?? 0;
            if (inv == null && !Text.Truthy(G("customer"))) continue;
            if (strict)
            {
                bool Pure(object v) => !Text.Truthy(v) || PureNumber.IsMatch(Text.TranslateDigits(Text.PyStr(v)).Trim());
                if (!Pure(G("invoice")) || !Pure(G("paid")) || !Pure(G("discount")))
                {
                    ok = false;
                    return new List<Payment>();
                }
            }
            if (paid == 0 && disc == 0) continue;
            outRows.Add(new Payment
            {
                Invoice = inv.HasValue ? (int?)(int)inv.Value : null,
                Customer = Text.Truthy(G("customer")) ? Text.PyStr(G("customer")).Trim() : "",
                Date = Text.ToDate(G("date")),
                Receipt = Text.Truthy(G("receipt")) ? Text.PyStr(G("receipt")).Trim() : "",
                Paid = paid,
                Discount = disc,
                Note = Text.Truthy(G("note")) ? Text.PyStr(G("note")) : "",
                Source = $"{fn} ص{page}",
                RowKey = $"{fn}|{page}|{idx}",
                Method = "جدول",
            });
        }
        return outRows;
    }

    // ------------------------------------------------------------ نص (احتياطي)
    /// <summary>مطابق لـ _rows_from_text في البرنامج الأصلي.</summary>
    internal static List<Payment> RowsFromText(string text, AppConfig cfg, string src, int pageNo, HashSet<int> known)
    {
        var outRows = new List<Payment>();
        string fn = Path.GetFileName(src);
        var lines = text.Split('\n');
        for (int lnNo = 0; lnNo < lines.Length; lnNo++)
        {
            string nline = Text.Norm(lines[lnNo]);
            var vals = Regex.Matches(nline, @"\d[\d,]*\.?\d*").Select(m => Text.ToNumber(m.Value)).ToList();
            int? inv = null;
            foreach (var v in vals)
            {
                if (v.HasValue && v.Value == Math.Floor(v.Value) && known.Contains((int)v.Value)
                    && v.Value < cfg.MinAmount * 100)
                {
                    inv = (int)v.Value;
                    break;
                }
            }
            if (inv == null) continue;
            var dte = Text.ToDate(nline);
            var amounts = vals.Where(v => v.HasValue && v.Value >= cfg.MinAmount && v.Value != inv.Value)
                              .Select(v => v.Value).ToList();
            if (dte.HasValue) amounts = amounts.Where(a => a != dte.Value.Year).ToList();
            if (amounts.Count == 0) continue;

            bool hasDisc = nline.Contains("خصم") || nline.Contains(Text.Reverse("خصم"));
            double paid = amounts[0], disc = 0;
            if (hasDisc && amounts.Count >= 2)
            {
                disc = amounts[^1];
            }
            else if (hasDisc && amounts.Count == 1 && !new[] { "تسديد", "واصل", "مسدد" }.Any(w => nline.Contains(w)))
            {
                paid = 0;
                disc = amounts[0];
            }
            outRows.Add(new Payment
            {
                Invoice = inv,
                Customer = "",
                Date = dte,
                Receipt = "",
                Paid = paid,
                Discount = disc,
                Note = "قراءة نصية - تحتاج مراجعة",
                Source = $"{fn} ص{pageNo}",
                RowKey = $"{fn}|{pageNo}|t{lnNo}",
                Method = "نص",
            });
        }
        return outRows;
    }

    // ------------------------------------------------------------ PDF
    public static List<Payment> ReadPdf(string path, AppConfig cfg, HashSet<int> knownInvoices)
    {
        var rows = new List<Payment>();
        using var doc = PdfDocument.Open(path);
        int pno = 0;
        foreach (var page in doc.GetPages())
        {
            pno++;
            var lines = GroupLines(page.GetWords().ToList());
            List<Payment> pageRows = new();
            var table = BuildPdfTable(lines, cfg);
            if (table != null)
            {
                pageRows = RowsFromTable(table, cfg, path, pno.ToString(), true, out bool tableOk);
                if (!tableOk) pageRows = new List<Payment>();
            }
            if (pageRows.Count == 0)
            {
                string text = string.Join("\n", lines.Select(l => string.Join(" ", l.Select(w => w.Text))));
                pageRows = RowsFromText(text, cfg, path, pno, knownInvoices);
            }
            rows.AddRange(pageRows);
        }
        return rows;
    }

    /// <summary>تجميع الكلمات في سطور حسب موضعها الرأسي، وكل سطر مرتب من اليسار إلى اليمين.</summary>
    internal static List<List<Word>> GroupLines(List<Word> words)
    {
        var sorted = words.OrderByDescending(w => w.BoundingBox.Top).ThenBy(w => w.BoundingBox.Left).ToList();
        var lines = new List<List<Word>>();
        double lineTop = double.NaN;
        foreach (var w in sorted)
        {
            if (lines.Count == 0 || Math.Abs(lineTop - w.BoundingBox.Top) > 3)
            {
                lines.Add(new List<Word>());
                lineTop = w.BoundingBox.Top;
            }
            lines[^1].Add(w);
        }
        foreach (var l in lines) l.Sort((a, b) => a.BoundingBox.Left.CompareTo(b.BoundingBox.Left));
        return lines;
    }

    /// <summary>تقسيم السطر إلى خلايا حسب الفراغات (أكبر من 12 نقطة).</summary>
    static List<(string Text, double Left, double Right)> GroupCells(List<Word> line)
    {
        var cells = new List<(string Text, double Left, double Right)>();
        List<Word> cur = null;
        double lastRight = 0;
        foreach (var w in line)
        {
            if (cur == null || w.BoundingBox.Left - lastRight > 12)
            {
                if (cur != null) cells.Add(CellOf(cur));
                cur = new List<Word>();
            }
            cur.Add(w);
            lastRight = Math.Max(lastRight, w.BoundingBox.Right);
        }
        if (cur != null) cells.Add(CellOf(cur));
        return cells;
    }

    static (string, double, double) CellOf(List<Word> ws) =>
        (string.Join(" ", ws.Select(w => w.Text)), ws.Min(w => w.BoundingBox.Left), ws.Max(w => w.BoundingBox.Right));

    /// <summary>يبني جدولاً من خلايا رأس الجدول (سطر يحتوي رقم السند والمبلغ/الخصم) ثم يوزّع بقية الكلمات على الأعمدة.</summary>
    internal static List<object[]> BuildPdfTable(List<List<Word>> lines, AppConfig cfg)
    {
        for (int h = 0; h < Math.Min(15, lines.Count); h++)
        {
            var headerCells = GroupCells(lines[h]);
            var keys = headerCells.Select(c => MatchHeader(c.Text, cfg)).ToList();
            if (!(keys.Contains("invoice") && (keys.Contains("paid") || keys.Contains("discount")))) continue;

            var table = new List<object[]>();
            table.Add(headerCells.Select(c => (object)c.Text).ToArray());
            var spans = headerCells.Select(c => (c.Left, c.Right)).ToList();
            for (int r = h + 1; r < lines.Count; r++)
            {
                var cellsText = new List<string>[headerCells.Count];
                for (int i = 0; i < cellsText.Length; i++) cellsText[i] = new List<string>();
                foreach (var w in lines[r])
                {
                    double center = (w.BoundingBox.Left + w.BoundingBox.Right) / 2;
                    int best = 0;
                    double bestDist = double.MaxValue;
                    for (int i = 0; i < spans.Count; i++)
                    {
                        double ccol = (spans[i].Left + spans[i].Right) / 2;
                        double dist = center >= spans[i].Left - 6 && center <= spans[i].Right + 6 ? 0 : Math.Abs(center - ccol);
                        if (dist < bestDist) { bestDist = dist; best = i; }
                    }
                    cellsText[best].Add(w.Text);
                }
                table.Add(cellsText.Select(l => (object)string.Join(" ", l)).ToArray());
            }
            return table;
        }
        return null;
    }
}
