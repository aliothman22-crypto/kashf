using System.Data;
using System.Data.Common;

namespace DebtCore;

/// <summary>
/// حفظ الكشف والزبائن والقوائم والتسديدات في قاعدة Access (أو أي قاعدة تطابق المخطط).
/// يعمل على أي DbConnection، والتطبيق يمرر اتصال Access (OLE DB) والاختبار يمرر SQLite.
/// </summary>
public static class DbSync
{
    public static Dictionary<string, int> Run(DbConnection conn, string title, DateTime reportDate,
                                              List<Debt> debts, List<Payment> ledger, Action<string> log)
    {
        DateTime D(DateTime d) => new DateTime(d.Year, d.Month, d.Day);   // تاريخ بدون وقت
        DateTime? DN(DateTime? d) => d.HasValue ? D(d.Value) : null;

        var stats = new Dictionary<string, int>
        {
            ["زبائن"] = 0, ["قوائم جديدة"] = 0, ["قوائم محدثة"] = 0, ["تسديدات جديدة"] = 0, ["تسديدات مكررة"] = 0,
        };
        var today = D(DateTime.Today);
        reportDate = D(reportDate);

        using var tx = conn.BeginTransaction();
        try
        {
            // الزبائن
            var custId = new Dictionary<string, object>();
            foreach (var name in debts.Where(d => d.Customer != "").Select(d => d.Customer).Distinct().OrderBy(s => s, StringComparer.Ordinal))
            {
                var cid = One(conn, tx, "SELECT [رقم الزبون] FROM [الزبائن] WHERE [اسم الزبون]=?", name);
                if (cid == null)
                {
                    Exec(conn, tx, "INSERT INTO [الزبائن] ([اسم الزبون]) VALUES (?)", name);
                    cid = One(conn, tx, "SELECT [رقم الزبون] FROM [الزبائن] WHERE [اسم الزبون]=?", name);
                    stats["زبائن"]++;
                }
                custId[name] = cid;
            }

            // الكشف
            var sid = One(conn, tx, "SELECT [رقم الكشف] FROM [كشوف المديونية] WHERE [عنوان الكشف]=? AND [تاريخ الكشف]=?",
                          title, reportDate);
            if (sid == null)
            {
                Exec(conn, tx, "INSERT INTO [كشوف المديونية] ([عنوان الكشف],[تاريخ الكشف],[تاريخ الاستيراد]) VALUES (?,?,?)",
                     title, reportDate, today);
                sid = One(conn, tx, "SELECT [رقم الكشف] FROM [كشوف المديونية] WHERE [عنوان الكشف]=? AND [تاريخ الكشف]=?",
                          title, reportDate);
            }

            // القوائم: إضافة أو تحديث
            var docNums = new HashSet<int>();
            foreach (var d in debts)
            {
                int? inv = d.InvoiceNumber;
                if (!inv.HasValue) continue;
                docNums.Add(inv.Value);
                object cid = d.Customer != null && custId.TryGetValue(d.Customer, out var c) ? c : null;
                if (One(conn, tx, "SELECT [رقم السند] FROM [القوائم] WHERE [رقم السند]=?", inv.Value) == null)
                {
                    Exec(conn, tx,
                         "INSERT INTO [القوائم] ([رقم السند],[رقم الكشف],[رقم الزبون],[النوع],[التاريخ],[تاريخ الاستحقاق],"
                         + "[القيمة],[المرتجع],[المسدد حسب الكشف],[الباقي حسب الكشف],[البيان]) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                         inv.Value, sid, cid, d.Type ?? "", DN(d.Date), DN(d.Due),
                         Money(d.Value), Money(d.Returns), Money(d.Paid), Money(d.Remaining), NoteText(d.Note));
                    stats["قوائم جديدة"]++;
                }
                else
                {
                    Exec(conn, tx,
                         "UPDATE [القوائم] SET [رقم الكشف]=?,[رقم الزبون]=?,[النوع]=?,[التاريخ]=?,[تاريخ الاستحقاق]=?,"
                         + "[القيمة]=?,[المرتجع]=?,[المسدد حسب الكشف]=?,[الباقي حسب الكشف]=?,[البيان]=? WHERE [رقم السند]=?",
                         sid, cid, d.Type ?? "", DN(d.Date), DN(d.Due),
                         Money(d.Value), Money(d.Returns), Money(d.Paid), Money(d.Remaining), NoteText(d.Note), inv.Value);
                    stats["قوائم محدثة"]++;
                }
            }

            // التسديدات: مطابقة بالمفتاح، ثم بالبيانات لمنع التكرار
            foreach (var p in ledger)
            {
                if (One(conn, tx, "SELECT [رقم التسديد] FROM [التسديدات] WHERE [مفتاح التكرار]=?", p.Id) != null)
                {
                    stats["تسديدات مكررة"]++;
                    continue;
                }
                int? inv = p.Invoice;
                decimal paid = Money(p.Paid), disc = Money(p.Discount);
                string receipt = p.Receipt ?? "";
                DateTime payDate = DN(p.Date) ?? DN(p.Imported) ?? today;

                if (inv.HasValue && One(conn, tx, "SELECT [رقم السند] FROM [القوائم] WHERE [رقم السند]=?", inv.Value) != null)
                {
                    var dup = One(conn, tx,
                        "SELECT [رقم التسديد] FROM [التسديدات] WHERE [رقم السند]=? AND [تاريخ التسديد]=? "
                        + "AND [المبلغ المسدد]=? AND [الخصم]=? AND [رقم الوصل]=?",
                        inv.Value, payDate, paid, disc, receipt);
                    if (dup != null)
                    {
                        stats["تسديدات مكررة"]++;
                        continue;
                    }
                }

                string note = p.Note ?? "";
                object cid = null;
                if (inv.HasValue && One(conn, tx, "SELECT [رقم السند] FROM [القوائم] WHERE [رقم السند]=?", inv.Value) == null)
                {
                    note = (note + " | رقم القائمة غير موجود في الكشف: " + inv.Value).Trim(' ', '|');
                    inv = null;
                }
                if (inv == null && p.Customer != null && custId.TryGetValue(p.Customer, out var c2)) cid = c2;

                Exec(conn, tx,
                     "INSERT INTO [التسديدات] ([تاريخ التسديد],[رقم السند],[رقم الزبون],[رقم الوصل],[المبلغ المسدد],"
                     + "[الخصم],[البيان],[المصدر],[تاريخ الإدخال],[مفتاح التكرار]) VALUES (?,?,?,?,?,?,?,?,?,?)",
                     payDate, inv, cid, receipt, paid, disc, note, p.Source ?? "", DN(p.Imported) ?? today, p.Id);
                stats["تسديدات جديدة"]++;
            }

            tx.Commit();
        }
        catch
        {
            tx.Rollback();
            throw;
        }
        log("قاعدة البيانات: " + string.Join("، ", stats.Select(kv => $"{kv.Key}: {kv.Value}")));
        return stats;
    }

    static decimal Money(double v) => Math.Round((decimal)v, 2);

    static string NoteText(object note) => note == null ? "" : Text.PyStr(note);

    /// <summary>
    /// Access (OLE DB) يستخدم علامات ? موضعية. SQLite (المستخدم في الاختبار فقط) يحتاج أسماء للمعاملات.
    /// </summary>
    static DbCommand Cmd(DbConnection c, DbTransaction tx, string sql, object[] ps)
    {
        var cmd = c.CreateCommand();
        cmd.Transaction = tx;
        bool named = c.GetType().Name.Contains("Sqlite");
        if (named)
        {
            int idx = 0;
            sql = System.Text.RegularExpressions.Regex.Replace(sql, @"\?", _ => "@p" + (idx++));
        }
        cmd.CommandText = sql;
        for (int i = 0; i < ps.Length; i++)
        {
            var prm = cmd.CreateParameter();
            if (named) prm.ParameterName = "@p" + i;
            prm.Value = ps[i] ?? DBNull.Value;
            cmd.Parameters.Add(prm);
        }
        return cmd;
    }

    static object One(DbConnection c, DbTransaction tx, string sql, params object[] ps)
    {
        using var cmd = Cmd(c, tx, sql, ps);
        var v = cmd.ExecuteScalar();
        return v == null || v == DBNull.Value ? null : v;
    }

    static void Exec(DbConnection c, DbTransaction tx, string sql, params object[] ps)
    {
        using var cmd = Cmd(c, tx, sql, ps);
        cmd.ExecuteNonQuery();
    }
}
