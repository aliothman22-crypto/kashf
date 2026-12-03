// منطق كشف المديونية (بدون واجهة) - يعمل في المتصفح وفي Node للاختبار.
// مطابق لمنطق البرنامج الأصلي: قراءة الكشف، قراءة التسديدات، مفتاح التكرار، الأرصدة والحالات.

const AR_DIGITS = { "٠": "0", "١": "1", "٢": "2", "٣": "3", "٤": "4", "٥": "5", "٦": "6", "٧": "7", "٨": "8", "٩": "9",
  "۰": "0", "۱": "1", "۲": "2", "۳": "3", "۴": "4", "۵": "5", "۶": "6", "۷": "7", "۸": "8", "۹": "9" };

export function translateDigits(s) {
  return String(s).replace(/[٠-٩۰-۹]/g, (c) => AR_DIGITS[c] ?? c);
}

export function norm(v) {
  if (v === null || v === undefined) return "";
  let s = translateDigits(v);
  s = s.replace(/ـ/g, "").replace(/[إأآٱ]/g, "ا");
  s = s.replace(/ة/g, "ه").replace(/ى/g, "ي").replace(/ی/g, "ي")
       .replace(/ک/g, "ك").replace(/ە/g, "ه").replace(/ۆ/g, "و").replace(/ێ/g, "ي");
  s = s.replace(/[ً-ْ]/g, "");
  return s.replace(/\s+/g, " ").trim().toLowerCase();
}

export function toNumber(v) {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "number") return Number.isFinite(v) ? v : null;
  let s = translateDigits(v).replace(/٬/g, ",").replace(/٫/g, ".").replace(/,/g, "").replace(/\s/g, "");
  const neg = s.startsWith("(") && s.endsWith(")");
  s = s.replace(/^\(|\)$/g, "");
  const m = s.match(/-?\d+(\.\d+)?/);
  if (!m) return null;
  const n = Number(m[0]);
  return neg ? -n : n;
}

// التاريخ يُخزَّن كسلسلة YYYY-MM-DD (بدون وقت) لتسهيل المقارنة
export function toDate(v) {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date) return isNaN(v) ? null : isoDay(v.getFullYear(), v.getMonth() + 1, v.getDate());
  const s = translateDigits(v).trim();
  let m = s.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return validDay(+m[1], +m[2], +m[3]);
  m = s.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  if (m) {
    return validDay(+m[3], +m[2], +m[1]) ?? validDay(+m[3], +m[1], +m[2]);
  }
  return null;
}

function isoDay(y, m, d) {
  return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
}
function validDay(y, m, d) {
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
  return isoDay(y, m, d);
}

// ---------------------------------------------------------------- ملف المديونية
const TEMPLATE = {
  invoice: ["رقم السند"], type: ["النوع"], customer: ["العميل", "الزبون"], date: ["التاريخ"],
  due: ["تاريخ الإستحقاق", "تاريخ الاستحقاق"], days: ["عدد الأيام المتبقية", "عدد الايام المتبقية"],
  value: ["القيمة"], returns: ["مرتجع", "المرتجع"], paid: ["المسدد"], remaining: ["الباقي"], note: ["البيان"],
};

// rows: مصفوفة صفوف (كل صف مصفوفة خلايا) من أول ورقة
export function parseDebtSheet(rows, fileName, todayIso) {
  let headerRow = -1, colmap = null;
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const vals = (rows[r] || []).map(norm);
    const found = {};
    for (const [key, names] of Object.entries(TEMPLATE)) {
      const i = vals.findIndex((v) => v && names.some((n) => norm(n) === v));
      if (i >= 0) found[key] = i;
    }
    if (found.invoice !== undefined && found.customer !== undefined) { headerRow = r; colmap = found; break; }
  }
  if (!colmap) throw new Error("لم يتم العثور على صف العناوين (رقم السند / العميل) في ملف المديونية.");

  const title = String((rows[0] || [])[0] ?? "").trim();
  const reportDate = toDate(title) || toDate(fileName) || todayIso;
  const docs = [];
  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const g = (k) => (k in colmap ? row[colmap[k]] : undefined);
    const inv = toNumber(g("invoice"));
    const cust = String(g("customer") ?? "").trim();
    if (!cust && (inv === null)) continue;
    if (inv === null) continue;
    docs.push({
      invoice: Math.trunc(inv),
      type: String(g("type") ?? ""),
      customer: cust,
      date: toDate(g("date")),
      due: toDate(g("due")),
      days: toNumber(g("days")),
      value: toNumber(g("value")) ?? 0,
      returns: toNumber(g("returns")) ?? 0,
      paid: toNumber(g("paid")) ?? 0,
      remaining: toNumber(g("remaining")) ?? 0,
      note: g("note") == null ? "" : String(g("note")),
    });
  }
  return { title, reportDate, docs };
}

// ---------------------------------------------------------------- ملف التسديد (Excel)
const PAY_HEADERS = {
  invoice: ["رقم السند", "رقم القائمة", "رقم القائمه", "القائمة", "القائمه", "رقم الفاتورة", "رقم الفاتوره", "الفاتورة", "فاتورة", "سند"],
  paid: ["المبلغ المسدد", "المسدد", "مبلغ التسديد", "التسديد", "تسديد", "الواصل", "واصل", "المقبوض", "مقبوض", "دفعة", "الدفعة", "المبلغ"],
  discount: ["الخصم", "خصم", "مبلغ الخصم"],
  date: ["تاريخ التسديد", "التاريخ", "تاريخ"],
  receipt: ["رقم الوصل", "الوصل", "وصل", "رقم الإيصال", "ايصال"],
  customer: ["العميل", "الزبون", "اسم العميل", "اسم الزبون"],
  note: ["البيان", "ملاحظات", "الملاحظات"],
};

function matchHeader(cell) {
  const c = norm(cell);
  if (!c) return null;
  let best = null, bestLen = 0;
  for (const [key, words] of Object.entries(PAY_HEADERS)) {
    for (const w of words) {
      const nw = norm(w);
      if (nw && c.includes(nw) && nw.length > bestLen) { best = key; bestLen = nw.length; }
    }
  }
  return best;
}

// يعيد التسديدات من ورقة واحدة. sheetName يُستخدم في مصدر السطر والمعرّف الاحتياطي.
export function parsePaymentSheet(rows, fileName, sheetName, minAmount = 1000) {
  let colmap = null, start = -1;
  for (let i = 0; i < Math.min(rows.length, 6); i++) {
    const m = {};
    (rows[i] || []).forEach((cell, j) => {
      const k = matchHeader(cell);
      if (k && !(k in m)) m[k] = j;
    });
    if (m.invoice !== undefined && (m.paid !== undefined || m.discount !== undefined)) { colmap = m; start = i + 1; break; }
  }
  if (!colmap) return [];
  const out = [];
  for (let idx = start; idx < rows.length; idx++) {
    const row = rows[idx] || [];
    const g = (k) => (k in colmap ? row[colmap[k]] : undefined);
    const inv = toNumber(g("invoice"));
    const paid = toNumber(g("paid")) ?? 0;
    const disc = toNumber(g("discount")) ?? 0;
    const cust = g("customer") == null ? "" : String(g("customer")).trim();
    if (inv === null && !cust) continue;
    if (paid === 0 && disc === 0) continue;
    out.push({
      invoice: inv === null ? null : Math.trunc(inv),
      customer: cust,
      date: toDate(g("date")),
      receipt: g("receipt") == null ? "" : String(g("receipt")).trim(),
      paid, discount: disc,
      note: g("note") == null ? "" : String(g("note")),
      source: `${fileName} / ${sheetName}`,
      rowKey: `${fileName}|${sheetName}|${idx}`,
    });
  }
  return out;
}

// ---------------------------------------------------------------- مفتاح التكرار
// نفس فكرة البرنامج الأصلي: الوصل (أو موقع السطر) + الرقم + التاريخ + المبالغ.
// ملاحظة: تجزئة SHA-256 في المتصفح، أما هنا فنستخدم دالة تجزئة بسيطة متزامنة للاختبار.
export function paymentBasis(p) {
  const tail = p.receipt ? p.receipt : p.rowKey;
  return `${p.invoice ?? "None"}|${p.date ?? "None"}|${p.paid}|${p.discount}|${tail}`;
}

// ---------------------------------------------------------------- الأرصدة
// docs: قوائم، stmts: { id -> reportDate }، payments: تسديدات (مع date و invoice و customer)
export function computeBalances(docs, payments) {
  const byInv = new Map();
  for (const p of payments) {
    if (p.invoice !== null && p.invoice !== undefined) {
      const arr = byInv.get(p.invoice) || []; arr.push(p); byInv.set(p.invoice, arr);
    }
  }
  const rows = docs.map((d) => {
    const pays = byInv.get(d.invoice) || [];
    let newPaid = 0, newDisc = 0;
    for (const p of pays) {
      const eff = p.date || p.imported || "9999-12-31";
      if (eff > d.reportDate) { newPaid += p.paid; newDisc += p.discount; }
    }
    const after = d.remaining - newPaid - newDisc;
    const status = after <= 0 ? "مصفاة" : (d.paid + newPaid + newDisc > 0 ? "مسددة جزئياً" : "غير مسددة");
    return { ...d, newPaid, newDisc, after, status };
  });

  // تسديدات على الحساب (بدون قائمة) لكل زبون
  const onAccount = new Map();
  for (const p of payments) {
    if ((p.invoice === null || p.invoice === undefined) && p.customer) {
      onAccount.set(p.customer, (onAccount.get(p.customer) || 0) + p.paid + p.discount);
    }
  }
  const custMap = new Map();
  for (const r of rows) {
    const c = custMap.get(r.customer) || { customer: r.customer, count: 0, value: 0, remaining: 0, after: 0, onAccount: 0 };
    c.count += 1; c.value += r.value; c.remaining += r.remaining; c.after += r.after;
    custMap.set(r.customer, c);
  }
  for (const c of custMap.values()) {
    c.onAccount = onAccount.get(c.customer) || 0;
    c.net = c.after - c.onAccount;
  }

  // تسديدات لا تطابق قائمة موجودة
  const docInv = new Set(docs.map((d) => d.invoice));
  const unmatched = payments.filter((p) => p.invoice !== null && p.invoice !== undefined && !docInv.has(p.invoice));

  return { rows, customers: [...custMap.values()].sort((a, b) => a.customer.localeCompare(b.customer, "ar")), unmatched, payments };
}

// ---------------------------------------------------------------- كشف حساب زبون واحد
// result: ناتج computeBalances ، payments: كل التسديدات
export function customerStatement(result, payments, customer) {
  const rows = result.rows.filter((r) => r.customer === customer).sort((a, b) => a.invoice - b.invoice);
  const invs = new Set(rows.map((r) => r.invoice));
  const reportOf = new Map(rows.map((r) => [r.invoice, r.reportDate]));
  const pays = payments
    .filter((p) => (p.invoice !== null && p.invoice !== undefined && invs.has(p.invoice))
                || ((p.invoice === null || p.invoice === undefined) && p.customer === customer))
    .map((p) => ({
      ...p,
      counted: p.invoice === null || p.invoice === undefined
        ? true
        : (p.date || p.imported || "9999-12-31") > reportOf.get(p.invoice),
    }))
    .sort((a, b) => (a.date || "").localeCompare(b.date || "") || String(a.invoice).localeCompare(String(b.invoice)));
  const sum = (k) => rows.reduce((a, r) => a + (Number(r[k]) || 0), 0);
  const totals = {
    value: sum("value"), returns: sum("returns"), paid: sum("paid"), remaining: sum("remaining"),
    newPaid: sum("newPaid"), newDisc: sum("newDisc"), after: sum("after"),
  };
  const onAccount = pays.filter((p) => p.invoice === null || p.invoice === undefined)
                        .reduce((a, p) => a + p.paid + p.discount, 0);
  return {
    customer, rows, payments: pays, totals, onAccount,
    net: totals.after - onAccount,
    cleared: rows.filter((r) => r.status === "مصفاة").length,
  };
}

export const STATEMENT_HEADERS = ["رقم السند", "النوع", "التاريخ", "الاستحقاق", "القيمة", "مرتجع",
  "المسدد (حسب الكشف)", "الباقي (حسب الكشف)", "تسديد جديد", "خصم جديد", "الباقي بعد التسديد والخصم", "الحالة", "البيان"];
export const PAYMENT_HEADERS = ["التاريخ", "رقم القائمة", "رقم الوصل", "المبلغ المسدد", "الخصم", "يُحتسب؟", "البيان", "المصدر"];

// صفوف ورقة Excel واحدة تحتوي كل قوائم الزبون ثم تفاصيل التسديد (مستند واحد لكل زبون)
export function statementRows(st, today) {
  const n = STATEMENT_HEADERS.length;
  const at = (label, value) => { const r = new Array(n).fill(""); r[0] = label; r[10] = value; return r; };
  const out = [
    [`كشف حساب الزبون: ${st.customer}`],
    [`تاريخ الإنشاء: ${today}`],
    [],
    STATEMENT_HEADERS,
    ...st.rows.map((r) => [r.invoice, r.type, r.date, r.due, r.value, r.returns, r.paid, r.remaining,
      r.newPaid, r.newDisc, r.after, r.status, r.note || ""]),
    ["المجموع", "", "", "", st.totals.value, st.totals.returns, st.totals.paid, st.totals.remaining,
      st.totals.newPaid, st.totals.newDisc, st.totals.after, "", ""],
    [],
    at("تسديدات على الحساب (بدون رقم قائمة)", st.onAccount),
    at("صافي مديونية الزبون", st.net),
    at("عدد القوائم المصفاة", st.cleared),
    [],
    ["تفاصيل التسديد"],
    PAYMENT_HEADERS,
    ...st.payments.map((p) => [p.date, p.invoice ?? "", p.receipt, p.paid, p.discount,
      p.counted ? "نعم" : "لا - ضمن الكشف", p.note || "", p.source || ""]),
  ];
  return out;
}

// اسم ورقة صالح في Excel (31 حرفاً، بدون رموز ممنوعة، وغير مكرر)
export function sheetName(name, used) {
  let base = String(name || "زبون").replace(/[\[\]:*?\/\\]/g, "-").trim().slice(0, 31) || "زبون";
  let candidate = base, k = 2;
  while (used.has(candidate)) {
    const suffix = ` (${k++})`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate);
  return candidate;
}

// ---------------------------------------------------------------- القوائم المستحقة (مضى على تاريخها مدة)
// إضافة أشهر تقويمية لتاريخ YYYY-MM-DD (31/10 + شهر = 30/11)
export function addMonths(iso, months) {
  const [y, m, d] = iso.split("-").map(Number);
  const total = (m - 1) + months;
  const ty = y + Math.floor(total / 12);
  const tm = ((total % 12) + 12) % 12 + 1;
  const last = new Date(Date.UTC(ty, tm, 0)).getUTCDate();
  return isoDay(ty, tm, Math.min(d, last));
}

export function daysBetween(a, b) {
  return Math.round((Date.parse(b + "T00:00:00Z") - Date.parse(a + "T00:00:00Z")) / 86400000);
}

// القوائم التي مضى على تاريخها عدد الأشهر المحدد (أو أكثر) وما زال عليها مبلغ مستحق بعد التسديد والخصم
export function overdueInvoices(result, refDate, months = 1) {
  const groups = new Map();
  for (const r of result.rows) {
    if (!r.date || !(r.after > 0.005)) continue;
    if (addMonths(r.date, months) > refDate) continue;
    const g = groups.get(r.customer) || { customer: r.customer, rows: [], total: 0 };
    g.rows.push({ invoice: r.invoice, date: r.date, due: r.due, ageDays: daysBetween(r.date, refDate),
                  after: r.after, status: r.status });
    g.total += r.after;
    groups.set(r.customer, g);
  }
  const list = [...groups.values()].sort((a, b) => a.customer.localeCompare(b.customer, "ar"));
  list.forEach((g) => g.rows.sort((a, b) => a.date.localeCompare(b.date) || a.invoice - b.invoice));
  return {
    refDate, months, groups: list,
    count: list.reduce((a, g) => a + g.rows.length, 0),
    total: list.reduce((a, g) => a + g.total, 0),
  };
}

export const OVERDUE_HEADERS = ["رقم القائمة", "تاريخ القائمة", "تاريخ الاستحقاق", "عمر القائمة (يوم)", "المبلغ المستحق", "الحالة"];

// ---------------------------------------------------------------- تفاصيل الفواتير (ملف المبيعات المفصّل)
// صف الفاتورة: رقم + نوع + تاريخ + عميل + طريقة دفع + إجمالي، تليه صفوف المواد التابعة لها.
const DETAIL_COLUMNS = {
  invoice: ["رقم الفاتورة", "رقم السند", "رقم القائمة"], type: ["النوع"], date: ["التاريخ"],
  customer: ["العميل", "الزبون"], pay: ["طريقة الدفع"], category: ["الصنف"], item: ["المادة"],
  expiry: ["تاريخ الصلاحية"], batch: ["رقم الوجبة"], cost: ["مركز الكلفة"], qty: ["الكمية"],
  gifts: ["الهدايا"], unit: ["الواحدة"], price: ["السعر"], discount: ["الحسم"],
  total: ["الاجمالي", "الإجمالي"], note: ["البيان"],
};

function detailHeader(rows) {
  for (let r = 0; r < Math.min(rows.length, 10); r++) {
    const vals = (rows[r] || []).map(norm);
    const map = {};
    for (const [key, names] of Object.entries(DETAIL_COLUMNS)) {
      const i = vals.findIndex((v) => v && names.some((n) => norm(n) === v));
      if (i >= 0) map[key] = i;
    }
    if (map.invoice !== undefined && map.item !== undefined && map.total !== undefined) return { row: r, map };
  }
  return null;
}

export function isInvoiceDetailsSheet(rows) {
  return detailHeader(rows) !== null;
}

// يقبل شكلين:
//  1) صف رأس للفاتورة (بدون مادة) تليه صفوف المواد بدون رقم (ملف المبيعات الأصلي).
//  2) رقم الفاتورة والزبون مكرران في كل صف مادة (مثل ورقة "التفاصيل")؛ هنا الإجمالي = مجموع المواد.
export function parseInvoiceDetailsSheet(rows) {
  const h = detailHeader(rows);
  if (!h) throw new Error("لم يتم العثور على عناوين ملف تفاصيل الفواتير (رقم الفاتورة / المادة / الاجمالي).");
  const c = h.map;
  const text = (v) => (v === null || v === undefined ? "" : String(v).trim());
  const byNo = new Map();
  const invoices = [];
  const getOrCreate = (no, g) => {
    let inv = byNo.get(no);
    if (!inv) {
      inv = { invoice: no, type: text(g("type")), date: toDate(g("date")), customer: text(g("customer")),
              pay: text(g("pay")), total: null, note: "", items: [], hasHeader: false };
      byNo.set(no, inv);
      invoices.push(inv);
    }
    return inv;
  };
  let cur = null;
  for (let r = h.row + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const g = (k) => (k in c ? row[c[k]] : undefined);
    const raw = toNumber(g("invoice"));
    const no = raw === null ? null : Math.trunc(raw);
    const isItem = text(g("item")) !== "" || text(g("category")) !== "";
    if (isItem) {
      const target = no !== null ? getOrCreate(no, g) : cur;
      if (!target) continue;
      cur = target;
      target.items.push({
        category: text(g("category")), item: text(g("item")), expiry: toDate(g("expiry")),
        batch: text(g("batch")), cost: text(g("cost")), qty: toNumber(g("qty")) ?? 0,
        gifts: toNumber(g("gifts")) ?? 0, unit: text(g("unit")), price: toNumber(g("price")) ?? 0,
        discount: toNumber(g("discount")) ?? 0, total: toNumber(g("total")) ?? 0,
      });
    } else if (no !== null && text(g("customer"))) {
      const inv = getOrCreate(no, g);
      inv.type = text(g("type")) || inv.type;
      inv.date = toDate(g("date")) || inv.date;
      inv.customer = text(g("customer")) || inv.customer;
      inv.pay = text(g("pay")) || inv.pay;
      inv.note = text(g("note")) || inv.note;
      inv.total = toNumber(g("total")) ?? inv.total;
      inv.hasHeader = true;
      cur = inv;
    }
  }
  for (const inv of invoices) {
    inv.itemsTotal = inv.items.reduce((a, it) => a + it.total, 0);
    if (!inv.hasHeader || inv.total === null) inv.total = inv.itemsTotal;
    inv.balanced = Math.abs(inv.itemsTotal - inv.total) < 0.5;
    delete inv.hasHeader;
  }
  return invoices;
}

// ورقة رؤوس الفواتير فقط (رقم، زبون، طريقة دفع، إجمالي) - مثل ورقة "الفواتير" في ملف التصدير
export function parseInvoiceHeadersSheet(rows) {
  for (let r = 0; r < Math.min(rows.length, 10); r++) {
    const vals = (rows[r] || []).map(norm);
    const find = (names) => vals.findIndex((v) => v && names.some((n) => norm(n) === v));
    const ci = find(DETAIL_COLUMNS.invoice), cp = find(DETAIL_COLUMNS.pay);
    if (ci < 0 || cp < 0 || find(DETAIL_COLUMNS.item) >= 0) continue;
    const ct = find(DETAIL_COLUMNS.type), cn = find(DETAIL_COLUMNS.note), cs = find(DETAIL_COLUMNS.total);
    const out = new Map();
    for (const row of rows.slice(r + 1)) {
      const no = toNumber((row || [])[ci]);
      if (no === null) continue;
      const t = (k) => (k < 0 || row[k] === null || row[k] === undefined ? "" : String(row[k]).trim());
      out.set(Math.trunc(no), { pay: t(cp), type: t(ct), note: t(cn), total: cs < 0 ? null : toNumber(row[cs]) });
    }
    return out;
  }
  return null;
}

// دمج معلومات الرؤوس (طريقة الدفع/النوع/البيان) في الفواتير المقروءة من ورقة التفاصيل
export function mergeInvoiceHeaders(invoices, headers) {
  if (!headers) return invoices;
  for (const inv of invoices) {
    const h = headers.get(inv.invoice);
    if (!h) continue;
    inv.pay = inv.pay || h.pay;
    inv.type = inv.type || h.type;
    inv.note = inv.note || h.note;
    if (h.total !== null && h.total !== undefined) {
      inv.total = h.total;
      inv.balanced = Math.abs(inv.itemsTotal - inv.total) < 0.5;
    }
  }
  return invoices;
}

export const ITEM_HEADERS = ["#", "الصنف", "المادة", "تاريخ الصلاحية", "رقم الوجبة", "الكمية", "الهدايا", "الواحدة", "السعر", "الحسم", "الإجمالي"];

export function itemRow(it, i) {
  return [i + 1, it.category, it.item, it.expiry || "", it.batch, it.qty, it.gifts, it.unit, it.price, it.discount, it.total];
}

// مقارنة الفاتورة بسطر الكشف (إن وجد): نفس الزبون ونفس القيمة
export function invoiceLink(inv, doc) {
  if (!doc) return { status: "غير موجودة في الكشف", ok: null };
  const sameValue = Math.abs((doc.value || 0) - inv.total) < 0.5;
  const sameCustomer = norm(doc.customer) === norm(inv.customer);
  return {
    ok: sameValue && sameCustomer,
    status: sameValue && sameCustomer ? "مطابقة للكشف"
      : !sameCustomer ? "اسم الزبون مختلف عن الكشف" : `القيمة مختلفة عن الكشف (${doc.value})`,
  };
}

// صفوف Excel لفواتير زبون واحد: كل فاتورة في كتلة مستقلة (عنوان + مواد + مجموع) يفصل بينها سطر فارغ
export function customerInvoicesRows(customer, invoices) {
  const out = [[`فواتير الزبون: ${customer}`], [`عدد الفواتير: ${invoices.length}`,
    "", `المجموع: ${invoices.reduce((a, x) => a + x.total, 0)}`], []];
  for (const inv of invoices) {
    out.push([`فاتورة رقم ${inv.invoice}`, `التاريخ: ${inv.date || ""}`, `النوع: ${inv.type}`,
      `طريقة الدفع: ${inv.pay}`, inv.note ? `البيان: ${inv.note}` : ""]);
    out.push(ITEM_HEADERS);
    inv.items.forEach((it, i) => out.push(itemRow(it, i)));
    out.push(["", "", "مجموع الفاتورة", "", "", inv.items.reduce((a, it) => a + it.qty, 0),
      inv.items.reduce((a, it) => a + it.gifts, 0), "", "", "", inv.total]);
    out.push([]);
  }
  return out;
}

export function groupInvoicesByCustomer(invoices) {
  const m = new Map();
  for (const inv of invoices) {
    if (!m.has(inv.customer)) m.set(inv.customer, []);
    m.get(inv.customer).push(inv);
  }
  for (const list of m.values()) list.sort((a, b) => (a.date || "").localeCompare(b.date || "") || a.invoice - b.invoice);
  return [...m.entries()].sort((a, b) => a[0].localeCompare(b[0], "ar"));
}

// ---------------------------------------------------------------- الربط مع "دفتر الحسابات"
// أسماء الأعمدة الشائعة في ملفات تصدير تطبيقات دفتر الحسابات
export const LEDGER_FIELDS = {
  customer: { label: "اسم الزبون", names: ["الاسم", "اسم العميل", "اسم الزبون", "العميل", "الزبون", "الحساب", "اسم الحساب", "name", "customer"] },
  date: { label: "التاريخ", names: ["التاريخ", "تاريخ", "date"] },
  credit: { label: "له (تسديد)", names: ["له", "دائن", "مدفوع", "المدفوع", "قبض", "مقبوض", "واصل", "credit"] },
  debit: { label: "عليه (دين)", names: ["عليه", "مدين", "دين", "debit"] },
  amount: { label: "المبلغ (عمود واحد)", names: ["المبلغ", "القيمة", "amount"] },
  kind: { label: "نوع الحركة", names: ["النوع", "نوع الحركة", "نوع العملية", "الحركة", "type"] },
  note: { label: "البيان", names: ["البيان", "التفاصيل", "الوصف", "ملاحظات", "ملاحظة", "note", "details"] },
};
const PAY_WORDS = ["تسديد", "دفعة", "قبض", "مقبوض", "واصل", "استلام", "له", "سداد"];

export function detectLedgerColumns(rows) {
  for (let r = 0; r < Math.min(rows.length, 10); r++) {
    const vals = (rows[r] || []).map(norm);
    const map = {};
    for (const [key, f] of Object.entries(LEDGER_FIELDS)) {
      const i = vals.findIndex((v, j) => v && !Object.values(map).includes(j) && f.names.some((n) => norm(n) === v));
      if (i >= 0) map[key] = i;
    }
    if (map.customer !== undefined && (map.credit !== undefined || map.amount !== undefined)) return { headerRow: r, map };
  }
  return { headerRow: 0, map: {} };
}

// صفوف الدفتر بعد صف العناوين؛ map: رقم العمود لكل حقل
export function parseLedgerRows(rows, headerRow, map) {
  const g = (row, k) => (map[k] === undefined || map[k] === null || map[k] < 0 ? undefined : row[map[k]]);
  const out = [];
  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const customer = String(g(row, "customer") ?? "").trim();
    if (!customer) continue;
    const credit = toNumber(g(row, "credit")) ?? 0;
    const debit = toNumber(g(row, "debit")) ?? 0;
    const amount = toNumber(g(row, "amount"));
    const kind = String(g(row, "kind") ?? "").trim();
    const note = String(g(row, "note") ?? "").trim();
    // التسديد: عمود "له" إن وُجد، وإلا المبلغ عندما يدل نوع الحركة أو البيان على تسديد
    let pay = 0;
    if (map.credit !== undefined && map.credit >= 0) pay = credit;
    else if (amount !== null) {
      const text = norm(kind + " " + note);
      if (PAY_WORDS.some((w) => text.includes(norm(w)))) pay = Math.abs(amount);
    }
    out.push({ row: r + 1, customer, date: toDate(g(row, "date")), pay, debit, amount, kind, note });
  }
  return out;
}

// مطابقة اسم الزبون في الدفتر مع أسماء البرنامج: تطابق تام بعد التوحيد، ثم احتواء فريد
export function matchCustomer(name, ourNames) {
  const n = norm(name);
  if (!n) return null;
  const exact = ourNames.filter((c) => norm(c) === n);
  if (exact.length === 1) return exact[0];
  const partial = ourNames.filter((c) => { const m = norm(c); return m.includes(n) || n.includes(m); });
  return partial.length === 1 ? partial[0] : null;
}

// تحويل حركات "له" إلى تسديدات: ربط الزبون، واستخراج رقم القائمة من البيان إن كان من قوائم نفس الزبون
export function ledgerPayments(entries, ourNames, docsByInvoice, fileName) {
  const seen = new Map();
  const rows = [];
  for (const e of entries) {
    if (!(e.pay > 0)) continue;
    const customer = matchCustomer(e.customer, ourNames);
    let invoice = null;
    if (customer) {
      const nums = (translateDigits(e.note).match(/\d+/g) || []).map(Number);
      invoice = nums.find((x) => docsByInvoice.has(x) && docsByInvoice.get(x).customer === customer) ?? null;
    }
    const basis0 = `ledger|${norm(e.customer)}|${e.date}|${e.pay}|${norm(e.note)}`;
    const k = (seen.get(basis0) || 0) + 1;
    seen.set(basis0, k);
    rows.push({
      ledgerName: e.customer, customer, invoice, date: e.date, paid: e.pay, discount: 0,
      receipt: "", note: e.note ? "دفتر الحسابات: " + e.note : "دفتر الحسابات",
      source: `دفتر الحسابات: ${fileName} صف ${e.row}`, basis: `${basis0}|#${k}`,
      status: !customer ? "زبون غير معروف" : invoice ? `مرتبط بالقائمة ${invoice}` : "على الحساب",
    });
  }
  return rows;
}

// حركات كل زبون بصيغة دفتر الحسابات (عليه / له / الرصيد). الرصيد النهائي = صافي المديونية في البرنامج.
export function ledgerExport(result) {
  const byCustomer = new Map();
  const add = (c, m) => { if (!byCustomer.has(c)) byCustomer.set(c, []); byCustomer.get(c).push(m); };
  const docOf = new Map(result.rows.map((r) => [r.invoice, r]));
  for (const r of result.rows) {
    add(r.customer, { date: r.date || r.reportDate, note: `قائمة رقم ${r.invoice}`, debit: r.value, credit: 0, order: 0 });
    if (r.returns) add(r.customer, { date: r.date || r.reportDate, note: `مرتجع - قائمة ${r.invoice}`, debit: 0, credit: r.returns, order: 1 });
    if (r.paid) add(r.customer, { date: r.reportDate, note: `مسدد حسب الكشف - قائمة ${r.invoice}`, debit: 0, credit: r.paid, order: 2 });
  }
  for (const p of result.payments || []) {
    const d = p.invoice !== null && p.invoice !== undefined ? docOf.get(p.invoice) : null;
    if (d) {
      const eff = p.date || p.imported || "9999-12-31";
      if (!(eff > d.reportDate)) continue;   // محسوب أصلاً ضمن "المسدد حسب الكشف"
      const ref = `قائمة ${p.invoice}` + (p.receipt ? ` - وصل ${p.receipt}` : "");
      if (p.paid) add(d.customer, { date: p.date, note: `تسديد - ${ref}`, debit: 0, credit: p.paid, order: 3 });
      if (p.discount) add(d.customer, { date: p.date, note: `خصم - ${ref}`, debit: 0, credit: p.discount, order: 4 });
    } else if ((p.invoice === null || p.invoice === undefined) && p.customer && result.customers.some((c) => c.customer === p.customer)) {
      add(p.customer, { date: p.date, note: "تسديد على الحساب" + (p.receipt ? ` - وصل ${p.receipt}` : ""), debit: 0, credit: p.paid + p.discount, order: 3 });
    }
  }
  const out = [];
  for (const [customer, moves] of [...byCustomer.entries()].sort((a, b) => a[0].localeCompare(b[0], "ar"))) {
    moves.sort((a, b) => (a.date || "").localeCompare(b.date || "") || a.order - b.order);
    let bal = 0;
    for (const m of moves) { bal += m.debit - m.credit; m.balance = bal; }
    out.push({ customer, moves, balance: bal });
  }
  return out;
}
