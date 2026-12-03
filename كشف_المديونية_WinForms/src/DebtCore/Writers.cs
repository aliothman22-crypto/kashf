using ClosedXML.Excel;

namespace DebtCore;

/// <summary>كتابة ملفات Excel: السجل الدائم وملف الزبون وملف الملخص (بنفس تخطيط البرنامج الأصلي).</summary>
public static class Writers
{
    const string Font = "Arial";
    const string NumFmt = "#,##0;(#,##0);-";
    static readonly XLColor HeadFill = XLColor.FromHtml("#1F4E78");
    static readonly XLColor TotalFill = XLColor.FromHtml("#DDEBF7");
    static readonly XLColor Thin = XLColor.FromHtml("#BFBFBF");

    static readonly string[] LedgerHeaders =
    {
        "المعرف", "تاريخ الإدخال", "التاريخ", "رقم القائمة", "العميل",
        "رقم الوصل", "المبلغ المسدد", "الخصم", "البيان", "المصدر", "طريقة القراءة",
    };

    // ------------------------------------------------------------ تنسيق مشترك
    static void StyleHeader(IXLRange r)
    {
        r.Style.Font.SetFontName(Font).Font.SetBold();
        r.Style.Font.FontColor = XLColor.White;
        r.Style.Fill.BackgroundColor = HeadFill;
        r.Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
        r.Style.Alignment.SetVertical(XLAlignmentVerticalValues.Center);
        r.Style.Alignment.WrapText = true;
        r.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.OutsideBorderColor = Thin;
        r.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.InsideBorderColor = Thin;
    }

    static void StyleBody(IXLRange r)
    {
        r.Style.Font.SetFontName(Font);
        r.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.OutsideBorderColor = Thin;
        r.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.InsideBorderColor = Thin;
        r.Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
        r.Style.Alignment.SetVertical(XLAlignmentVerticalValues.Center);
    }

    static void StyleTotal(IXLRange r)
    {
        r.Style.Font.SetFontName(Font).Font.SetBold();
        r.Style.Fill.BackgroundColor = TotalFill;
        r.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.OutsideBorderColor = Thin;
        r.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        r.Style.Border.InsideBorderColor = Thin;
    }

    /// <summary>عرض الأعمدة حسب المحتوى مع حد أدنى وأقصى (مثل _autowidth).</summary>
    static void AutoWidth(IXLWorksheet ws, int first, int last, double minw = 10, double maxw = 45)
    {
        var widths = new Dictionary<int, int>();
        foreach (var cell in ws.RangeUsed()?.CellsUsed() ?? Enumerable.Empty<IXLCell>())
        {
            if (cell.FormulaA1 != null && cell.FormulaA1.Length > 0) continue;
            if (!cell.Value.IsBlank)
            {
                string s = cell.Value.ToString();
                int c = cell.Address.ColumnNumber;
                widths[c] = Math.Max(widths.GetValueOrDefault(c), s.Length);
            }
        }
        foreach (var kv in widths)
            ws.Column(kv.Key).Width = Math.Max(minw, Math.Min(maxw, kv.Value + 3));
    }

    static string Fmt(DateTime d) => d.ToString("yyyy-MM-dd");

    // ------------------------------------------------------------ السجل الدائم
    public static void SaveLedger(string path, List<Payment> items)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("سجل التسديدات");
        ws.RightToLeft = true;
        for (int i = 0; i < LedgerHeaders.Length; i++) ws.Cell(1, i + 1).Value = LedgerHeaders[i];
        StyleHeader(ws.Range(1, 1, 1, LedgerHeaders.Length));
        int r = 2;
        foreach (var p in items)
        {
            ws.Cell(r, 1).Value = p.Id;
            SetDate(ws.Cell(r, 2), p.Imported);
            SetDate(ws.Cell(r, 3), p.Date);
            if (p.Invoice.HasValue) ws.Cell(r, 4).Value = p.Invoice.Value;
            ws.Cell(r, 5).Value = p.Customer ?? "";
            ws.Cell(r, 6).Value = p.Receipt ?? "";
            ws.Cell(r, 7).Value = p.Paid;
            ws.Cell(r, 8).Value = p.Discount;
            ws.Cell(r, 9).Value = p.Note ?? "";
            ws.Cell(r, 10).Value = p.Source ?? "";
            ws.Cell(r, 11).Value = p.Method ?? "";
            ws.Cell(r, 2).Style.DateFormat.Format = "yyyy-mm-dd";
            ws.Cell(r, 3).Style.DateFormat.Format = "yyyy-mm-dd";
            ws.Cell(r, 7).Style.NumberFormat.Format = NumFmt;
            ws.Cell(r, 8).Style.NumberFormat.Format = NumFmt;
            r++;
        }
        AutoWidth(ws, 1, LedgerHeaders.Length);
        wb.SaveAs(path);
    }

    static void SetDate(IXLCell cell, DateTime? d)
    {
        if (d.HasValue) cell.Value = d.Value;
    }

    // ------------------------------------------------------------ ملف الزبون
    static readonly string[] InvHeaders =
    {
        "رقم السند", "النوع", "التاريخ", "تاريخ الإستحقاق", "عدد الأيام المتبقية",
        "القيمة", "مرتجع", "المسدد (حسب الكشف)", "الباقي (حسب الكشف)",
        "تسديد جديد", "خصم جديد", "الباقي بعد التسديد والخصم", "الحالة", "البيان",
    };

    static readonly string[] PayHeaders =
    {
        "التاريخ", "رقم القائمة", "رقم الوصل", "المبلغ المسدد", "الخصم",
        "نسبة الخصم من القائمة", "يُحتسب؟", "البيان", "المصدر",
    };

    const string PaySheet = "تفاصيل التسديد";

    public static void WriteCustomerFile(string path, string customer, string title, DateTime reportDate,
                                         List<Debt> invoices, List<Payment> payments)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("كشف الحساب");
        ws.RightToLeft = true;
        int nc = InvHeaders.Length;

        ws.Cell(1, 1).Value = $"كشف حساب الزبون: {customer}";
        ws.Cell(1, 1).Style.Font.SetFontName(Font).Font.SetBold().Font.FontSize = 14;
        ws.Range(1, 1, 1, nc).Merge().Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
        ws.Cell(2, 1).Value = $"المصدر: {title}  |  تاريخ الكشف: {Fmt(reportDate)}  |  تاريخ الإنشاء: {Fmt(DateTime.Today)}";
        ws.Cell(2, 1).Style.Font.SetFontName(Font).Font.SetItalic().Font.FontColor = XLColor.FromHtml("#595959");
        ws.Range(2, 1, 2, nc).Merge().Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

        const int hr = 4;
        for (int i = 0; i < nc; i++) ws.Cell(hr, i + 1).Value = InvHeaders[i];
        StyleHeader(ws.Range(hr, 1, hr, nc));

        // ورقة التسديد أولاً لأن الصيغ تعتمد عليها
        var ps = wb.AddWorksheet(PaySheet);
        ps.RightToLeft = true;
        for (int i = 0; i < PayHeaders.Length; i++) ps.Cell(1, i + 1).Value = PayHeaders[i];
        StyleHeader(ps.Range(1, 1, 1, PayHeaders.Length));
        var sorted = payments
            .OrderBy(p => p.Date ?? DateTime.MinValue)
            .ThenBy(p => p.Invoice?.ToString() ?? "None", StringComparer.Ordinal)
            .ToList();
        int k = 2;
        foreach (var p in sorted)
        {
            SetDate(ps.Cell(k, 1), p.Date);
            if (p.Invoice.HasValue) ps.Cell(k, 2).Value = p.Invoice.Value;
            ps.Cell(k, 3).Value = p.Receipt ?? "";
            ps.Cell(k, 4).Value = p.Paid;
            ps.Cell(k, 5).Value = p.Discount;
            ps.Cell(k, 6).FormulaA1 = $"IFERROR(E{k}/INDEX('كشف الحساب'!$F:$F,MATCH(B{k},'كشف الحساب'!$A:$A,0)),\"\")";
            ps.Cell(k, 7).Value = p.Counted ? "نعم" : "لا - ضمن الكشف";
            ps.Cell(k, 8).Value = p.Note ?? "";
            ps.Cell(k, 9).Value = p.Source ?? "";
            ps.Cell(k, 1).Style.DateFormat.Format = "yyyy-mm-dd";
            ps.Cell(k, 4).Style.NumberFormat.Format = NumFmt;
            ps.Cell(k, 5).Style.NumberFormat.Format = NumFmt;
            ps.Cell(k, 6).Style.NumberFormat.Format = "0.0%";
            k++;
        }
        int lastP = Math.Max(payments.Count + 1, 2);
        if (payments.Count > 0) StyleBody(ps.Range(2, 1, lastP, PayHeaders.Length));
        int tp = lastP + 1;
        ps.Cell(tp, 1).Value = "المجموع";
        ps.Cell(tp, 4).FormulaA1 = $"SUM(D2:D{lastP})";
        ps.Cell(tp, 5).FormulaA1 = $"SUM(E2:E{lastP})";
        StyleTotal(ps.Range(tp, 1, tp, PayHeaders.Length));
        ps.Cell(tp, 4).Style.NumberFormat.Format = NumFmt;
        ps.Cell(tp, 5).Style.NumberFormat.Format = NumFmt;
        ps.Cell(tp + 2, 1).Value = "ملاحظة: التسديدات التي تاريخها قبل أو يساوي تاريخ الكشف تظهر هنا للسجل فقط "
                                  + "(يُحتسب؟ = لا) لأنها موجودة أصلاً في عمود المسدد بالكشف.";
        ps.Cell(tp + 2, 1).Style.Font.SetFontName(Font).Font.SetItalic().Font.FontColor = XLColor.FromHtml("#7F7F7F");
        AutoWidth(ps, 1, PayHeaders.Length);

        string Rng(string col) => $"'{PaySheet}'!${col}$2:${col}${lastP}";

        int r = hr + 1;
        foreach (var inv in invoices)
        {
            SetDate(ws.Cell(r, 3), inv.Date);
            SetDate(ws.Cell(r, 4), inv.Due);
            if (inv.InvoiceNumber.HasValue) ws.Cell(r, 1).Value = inv.InvoiceNumber.Value;
            ws.Cell(r, 2).Value = inv.Type ?? "";
            if (inv.Days.HasValue) ws.Cell(r, 5).Value = inv.Days.Value;
            ws.Cell(r, 6).Value = inv.Value;
            ws.Cell(r, 7).Value = inv.Returns;
            ws.Cell(r, 8).Value = inv.Paid;
            ws.Cell(r, 9).Value = inv.Remaining;
            ws.Cell(r, 10).FormulaA1 = $"SUMIFS({Rng("D")},{Rng("B")},A{r},{Rng("G")},\"نعم\")";
            ws.Cell(r, 11).FormulaA1 = $"SUMIFS({Rng("E")},{Rng("B")},A{r},{Rng("G")},\"نعم\")";
            ws.Cell(r, 12).FormulaA1 = $"I{r}-J{r}-K{r}";
            ws.Cell(r, 13).FormulaA1 = $"IF(L{r}<=0,\"مصفاة\",IF(H{r}+J{r}+K{r}>0,\"مسددة جزئياً\",\"غير مسددة\"))";
            ws.Cell(r, 14).Value = inv.Note == null ? "" : Text.PyStr(inv.Note);
            r++;
        }
        int last = r - 1;
        if (invoices.Count > 0) StyleBody(ws.Range(hr + 1, 1, last, nc));
        for (int rr = hr + 1; rr <= last; rr++)
        {
            ws.Cell(rr, 3).Style.DateFormat.Format = "yyyy-mm-dd";
            ws.Cell(rr, 4).Style.DateFormat.Format = "yyyy-mm-dd";
            for (int c = 6; c <= 12; c++) ws.Cell(rr, c).Style.NumberFormat.Format = NumFmt;
            ws.Cell(rr, 5).Style.NumberFormat.Format = "0;[Red]-0";
        }

        int t = last + 1;
        ws.Cell(t, 1).Value = "المجموع";
        for (int c = 6; c <= 12; c++)
        {
            string L = ColLetter(c);
            ws.Cell(t, c).FormulaA1 = $"SUM({L}{hr + 1}:{L}{last})";
            ws.Cell(t, c).Style.NumberFormat.Format = NumFmt;
        }
        StyleTotal(ws.Range(t, 1, t, nc));

        int s = t + 2;
        ws.Cell(s, 1).Value = "تسديدات على الحساب (بدون رقم قائمة)";
        ws.Cell(s, 1).Style.Font.SetFontName(Font).Font.SetBold();
        ws.Cell(s, 12).FormulaA1 = $"SUMIFS({Rng("D")},{Rng("B")},\"\",{Rng("G")},\"نعم\")+SUMIFS({Rng("E")},{Rng("B")},\"\",{Rng("G")},\"نعم\")";
        ws.Cell(s + 1, 1).Value = "صافي مديونية الزبون";
        ws.Cell(s + 1, 1).Style.Font.SetFontName(Font).Font.SetBold().Font.FontSize = 12;
        ws.Cell(s + 1, 12).FormulaA1 = $"L{t}-L{s}";
        ws.Cell(s + 1, 12).Style.Font.SetFontName(Font).Font.SetBold().Font.FontSize = 12;
        ws.Cell(s + 1, 12).Style.Font.FontColor = XLColor.FromHtml("#C00000");
        ws.Cell(s, 12).Style.NumberFormat.Format = NumFmt;
        ws.Cell(s + 1, 12).Style.NumberFormat.Format = NumFmt;
        ws.Cell(s + 2, 1).Value = "عدد القوائم المصفاة";
        ws.Cell(s + 2, 1).Style.Font.SetFontName(Font).Font.SetBold();
        ws.Cell(s + 2, 12).FormulaA1 = $"COUNTIF(M{hr + 1}:M{last},\"مصفاة\")";

        AutoWidth(ws, 1, nc);
        ws.Column(2).Width = 24;
        ws.SheetView.FreezeRows(hr);
        wb.SaveAs(path);
    }

    static string ColLetter(int c)
    {
        string s = "";
        while (c > 0)
        {
            int m = (c - 1) % 26;
            s = (char)('A' + m) + s;
            c = (c - 1) / 26;
        }
        return s;
    }

    // ------------------------------------------------------------ ملف الملخص
    public static void WriteSummary(string path, string title, DateTime reportDate,
                                    Dictionary<string, CustomerBucket> customers,
                                    Dictionary<string, string> files,
                                    List<Payment> unmatched, int newCount)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("ملخص الزبائن");
        ws.RightToLeft = true;
        string[] heads =
        {
            "#", "العميل", "عدد القوائم", "القيمة", "مرتجع", "المسدد (حسب الكشف)",
            "الباقي (حسب الكشف)", "تسديد جديد", "خصم جديد", "صافي المديونية", "أقدم استحقاق",
            "أكثر أيام تأخير", "ملف الزبون",
        };
        ws.Cell(1, 1).Value = $"ملخص {title}";
        ws.Cell(1, 1).Style.Font.SetFontName(Font).Font.SetBold().Font.FontSize = 14;
        ws.Range(1, 1, 1, heads.Length).Merge().Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
        for (int i = 0; i < heads.Length; i++) ws.Cell(3, i + 1).Value = heads[i];
        StyleHeader(ws.Range(3, 1, 3, heads.Length));

        int r = 4, n = 0;
        foreach (var kv in customers)
        {
            n++;
            var inv = kv.Value.Invoices;
            var overdue = inv.Where(x => x.Days.HasValue).Select(x => x.Days.Value).ToList();
            ws.Cell(r, 1).Value = n;
            ws.Cell(r, 2).Value = kv.Key;
            ws.Cell(r, 3).Value = inv.Count;
            ws.Cell(r, 4).Value = inv.Sum(x => x.Value);
            ws.Cell(r, 5).Value = inv.Sum(x => x.Returns);
            ws.Cell(r, 6).Value = inv.Sum(x => x.Paid);
            ws.Cell(r, 7).Value = inv.Sum(x => x.Remaining);
            ws.Cell(r, 8).Value = kv.Value.NewPaid;
            ws.Cell(r, 9).Value = kv.Value.NewDisc;
            ws.Cell(r, 10).FormulaA1 = $"G{r}-H{r}-I{r}";
            var dues = inv.Where(x => x.Due.HasValue).Select(x => x.Due.Value).ToList();
            if (dues.Count > 0) ws.Cell(r, 11).Value = dues.Min();
            ws.Cell(r, 12).Value = overdue.Count > 0 && overdue.Min() < 0 ? -overdue.Min() : 0;
            var link = ws.Cell(r, 13);
            link.Value = "فتح";
            link.SetHyperlink(new XLHyperlink(Path.GetRelativePath(Path.GetDirectoryName(path)!, files[kv.Key])));
            link.Style.Font.SetFontName(Font).Font.FontColor = XLColor.FromHtml("#0563C1");
            link.Style.Font.SetUnderline();
            r++;
        }
        int last = r - 1;
        if (customers.Count > 0)
        {
            StyleBody(ws.Range(4, 1, last, heads.Length));
            for (int rr = 4; rr <= last; rr++)
            {
                for (int c = 4; c <= 10; c++) ws.Cell(rr, c).Style.NumberFormat.Format = NumFmt;
                ws.Cell(rr, 11).Style.DateFormat.Format = "yyyy-mm-dd";
            }
        }
        int t = last + 1;
        ws.Cell(t, 2).Value = "المجموع الكلي";
        ws.Cell(t, 3).FormulaA1 = $"SUM(C4:C{last})";
        for (int c = 4; c <= 10; c++)
        {
            ws.Cell(t, c).FormulaA1 = $"SUM({ColLetter(c)}4:{ColLetter(c)}{last})";
            ws.Cell(t, c).Style.NumberFormat.Format = NumFmt;
        }
        StyleTotal(ws.Range(t, 1, t, heads.Length));
        ws.Cell(t + 2, 2).Value = $"تاريخ الكشف: {Fmt(reportDate)} | تسديدات جديدة مُدخلة في هذا التشغيل: {newCount}";
        ws.Cell(t + 2, 2).Style.Font.SetFontName(Font).Font.SetItalic().Font.FontColor = XLColor.FromHtml("#595959");
        AutoWidth(ws, 1, heads.Length);
        ws.Column(2).Width = 48;
        ws.SheetView.FreezeColumns(2);
        ws.SheetView.FreezeRows(3);

        var us = wb.AddWorksheet("تسديدات غير مطابقة");
        us.RightToLeft = true;
        string[] uh = { "التاريخ", "رقم القائمة", "العميل (من الملف)", "رقم الوصل", "المبلغ المسدد", "الخصم", "السبب", "المصدر" };
        for (int i = 0; i < uh.Length; i++) us.Cell(1, i + 1).Value = uh[i];
        StyleHeader(us.Range(1, 1, 1, uh.Length));
        int k = 2;
        foreach (var p in unmatched)
        {
            SetDate(us.Cell(k, 1), p.Date);
            if (p.Invoice.HasValue) us.Cell(k, 2).Value = p.Invoice.Value;
            us.Cell(k, 3).Value = p.Customer ?? "";
            us.Cell(k, 4).Value = p.Receipt ?? "";
            us.Cell(k, 5).Value = p.Paid;
            us.Cell(k, 6).Value = p.Discount;
            us.Cell(k, 7).Value = p.Reason ?? "";
            us.Cell(k, 8).Value = p.Source ?? "";
            us.Cell(k, 1).Style.DateFormat.Format = "yyyy-mm-dd";
            us.Cell(k, 5).Style.NumberFormat.Format = NumFmt;
            us.Cell(k, 6).Style.NumberFormat.Format = NumFmt;
            k++;
        }
        if (unmatched.Count > 0) StyleBody(us.Range(2, 1, unmatched.Count + 1, uh.Length));
        AutoWidth(us, 1, uh.Length);
        wb.SaveAs(path);
    }
}

/// <summary>بيانات زبون واحد أثناء التشغيل.</summary>
public class CustomerBucket
{
    public List<Debt> Invoices = new();
    public List<Payment> Payments = new();
    public double NewPaid;
    public double NewDisc;
}
