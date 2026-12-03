// الواجهة + Firebase (Auth و Firestore). الملف يُحمَّل كوحدة ES.
import { initializeApp } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js";
import { getAuth, onAuthStateChanged, signInWithEmailAndPassword, signOut }
  from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { getFirestore, collection, doc, getDocs, setDoc, addDoc, writeBatch }
  from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";
import { parseDebtSheet, parsePaymentSheet, paymentBasis, computeBalances,
         customerStatement, statementRows, sheetName, STATEMENT_HEADERS, PAYMENT_HEADERS,
         overdueInvoices, OVERDUE_HEADERS, isInvoiceDetailsSheet, parseInvoiceDetailsSheet,
         ITEM_HEADERS, itemRow, invoiceLink, customerInvoicesRows, groupInvoicesByCustomer,
         parseInvoiceHeadersSheet, mergeInvoiceHeaders, LEDGER_FIELDS, detectLedgerColumns,
         parseLedgerRows, ledgerPayments, ledgerExport, norm } from "./logic.js";

// ---- إعدادات المشروع (kasf-b98a2). apiKey و appId و messagingSenderId من تطبيق الويب في Firebase.
const firebaseConfig = {
  apiKey: "AIzaSyBXj4OoaNJIsFTkh7hkHXkyGRLAyZp3CoU",
  authDomain: "kasf-b98a2.firebaseapp.com",
  projectId: "kasf-b98a2",
  storageBucket: "kasf-b98a2.firebasestorage.app",
  messagingSenderId: "1046247129186",
  appId: "1:1046247129186:web:0b5b26be83e47738f2113b",
  measurementId: "G-43T18FVFVS",
};

const XLSX_CDN = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/xlsx.mjs";
const $ = (id) => document.getElementById(id);

// رقم الإصدار (يظهر في رأس الصفحة، ونفسه في ملف APK و EXE)
export const APP_VERSION = "1.5.0";
$("version").textContent = "الإصدار " + APP_VERSION;

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
let XLSX = null;

// ---------------------------------------------------------------- تسجيل الدخول
$("loginForm").addEventListener("submit", async (e) => {
  e.preventDefault();
  $("loginError").textContent = "";
  try {
    await signInWithEmailAndPassword(auth, $("email").value.trim(), $("password").value);
  } catch (err) {
    $("loginError").textContent = "تعذر تسجيل الدخول: " + (err.code || err.message);
  }
});
$("logout").addEventListener("click", () => signOut(auth));

onAuthStateChanged(auth, async (user) => {
  $("login").hidden = !!user;
  $("app").hidden = !user;
  $("logout").hidden = !user;
  if (user) {
    if (!XLSX) XLSX = await import(XLSX_CDN);
    await refresh();
  }
});

// ---------------------------------------------------------------- قراءة الملفات
function readFile(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(new Uint8Array(r.result));
    r.onerror = () => reject(r.error);
    r.readAsArrayBuffer(file);
  });
}

async function sheetRowsOf(file) {
  const wb = XLSX.read(await readFile(file), { type: "array", cellDates: true });
  return wb.SheetNames.map((name) => ({
    name,
    rows: XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: "", raw: true }),
  }));
}

async function sha256Hex(text) {
  const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
  return [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, "0")).join("").slice(0, 24);
}

const log = (msg) => { $("log").textContent += msg + "\n"; };

// ---------------------------------------------------------------- الاستيراد
$("importBtn").addEventListener("click", async () => {
  const debtFile = $("debtFile").files[0];
  if (!debtFile) { alert("اختر ملف المديونية أولاً"); return; }
  $("log").textContent = "";
  $("importBtn").disabled = true;
  try {
    const debtSheets = await sheetRowsOf(debtFile);
    const { title, reportDate, docs } = parseDebtSheet(debtSheets[0].rows, debtFile.name, todayIso());
    log(`تم قراءة ${docs.length} قائمة من "${title}" بتاريخ ${reportDate}`);

    // قراءة التسديدات
    const payRows = [];
    for (const f of $("payFiles").files) {
      let count = 0;
      for (const sheet of await sheetRowsOf(f)) {
        const rows = parsePaymentSheet(sheet.rows, f.name, sheet.name);
        count += rows.length;
        payRows.push(...rows);
      }
      log(`${f.name}: ${count} سطر مقروء`);
    }
    const payments = [];
    for (const p of payRows) {
      payments.push({ ...p, id: await sha256Hex(paymentBasis(p)) });
    }

    // الكتابة إلى Firestore
    const stRef = await addDoc(collection(db, "statements"), { title, reportDate, importedAt: new Date().toISOString() });
    const batch = writeBatch(db);
    for (const d of docs) {
      batch.set(doc(db, "documents", String(d.invoice)), { ...d, reportDate, statementId: stRef.id });
    }
    const existing = new Set((await getDocs(collection(db, "payments"))).docs.map((x) => x.id));
    let added = 0;
    for (const p of payments) {
      if (existing.has(p.id)) continue;
      added++;
      batch.set(doc(db, "payments", p.id), {
        invoice: p.invoice, customer: p.customer, date: p.date, receipt: p.receipt,
        paid: p.paid, discount: p.discount, note: p.note, source: p.source, imported: todayIso(),
      });
    }
    await batch.commit();
    log(`تم الحفظ: ${docs.length} قائمة، تسديدات جديدة: ${added}، مكررة: ${payments.length - added}`);
    await refresh();
  } catch (err) {
    log("خطأ: " + err.message);
  } finally {
    $("importBtn").disabled = false;
  }
});

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

// ---------------------------------------------------------------- العرض
let current = null;

async function refresh() {
  const [dSnap, pSnap] = await Promise.all([getDocs(collection(db, "documents")), getDocs(collection(db, "payments"))]);
  const docs = dSnap.docs.map((x) => ({ ...x.data(), _id: x.id }));
  const payments = pSnap.docs.map((x) => ({ ...x.data(), id: x.id }));
  current = computeBalances(docs, payments);
  // الفواتير تُقرأ منفصلة: إن لم تُحدَّث قواعد Firestore تبقى بقية البرنامج تعمل
  current.invoices = new Map();
  current.invoiceError = null;
  try {
    const iSnap = await getDocs(collection(db, "invoices"));
    for (const x of iSnap.docs) current.invoices.set(Number(x.id), x.data());
  } catch (err) {
    current.invoiceError = err.code === "permission-denied"
      ? "لا يمكن قراءة الفواتير: انشر قواعد Firestore المحدّثة (فيها مجموعة invoices)."
      : "تعذر قراءة الفواتير: " + (err.message || err);
  }
  render();
}

function fmt(n) {
  return Number(n || 0).toLocaleString("en-US", { maximumFractionDigits: 2 });
}
function cell(v) {
  const td = document.createElement("td");
  td.textContent = v === null || v === undefined ? "" : v;
  return td;
}
function table(headers, rows) {
  const t = document.createElement("table");
  const thead = document.createElement("thead");
  const hr = document.createElement("tr");
  headers.forEach((h) => { const th = document.createElement("th"); th.textContent = h; hr.appendChild(th); });
  thead.appendChild(hr); t.appendChild(thead);
  const tb = document.createElement("tbody");
  rows.forEach((r) => { const tr = document.createElement("tr"); r.forEach((v) => tr.appendChild(cell(v))); tb.appendChild(tr); });
  t.appendChild(tb);
  return t;
}

function render() {
  const { rows, customers, unmatched } = current;
  const net = customers.reduce((a, c) => a + c.net, 0);
  const statusCount = rows.reduce((m, r) => ((m[r.status] = (m[r.status] || 0) + 1), m), {});
  $("cards").innerHTML = `
    <div class="card"><b>صافي المديونية</b><span>${fmt(net)}</span></div>
    <div class="card"><b>القوائم</b><span>${rows.length}</span></div>
    <div class="card"><b>مصفاة</b><span>${statusCount["مصفاة"] || 0}</span></div>
    <div class="card"><b>غير مسددة</b><span>${statusCount["غير مسددة"] || 0}</span></div>`;

  renderCustomers();
  renderOverdue();
  renderInvoices();
  if (openCustomer) openStatement(openCustomer, false);   // تحديث الكشف المفتوح بعد الاستيراد

  $("docs").innerHTML = "";
  $("docs").appendChild(table(
    ["رقم السند", "الزبون", "التاريخ", "الاستحقاق", "القيمة", "الباقي (حسب الكشف)", "تسديد جديد", "خصم جديد", "الباقي بعد التسديد", "الحالة"],
    rows.map((r) => [r.invoice, r.customer, r.date, r.due, fmt(r.value), fmt(r.remaining), fmt(r.newPaid), fmt(r.newDisc), fmt(r.after), r.status])
  ));

  $("unmatched").innerHTML = unmatched.length === 0
    ? "<p>لا توجد تسديدات غير مطابقة.</p>"
    : "";
  if (unmatched.length) {
    $("unmatched").appendChild(table(
      ["رقم القائمة", "التاريخ", "المبلغ", "الخصم", "المصدر"],
      unmatched.map((p) => [p.invoice, p.date, fmt(p.paid), fmt(p.discount), p.source])
    ));
  }
}

// ---------------------------------------------------------------- قائمة الزبائن + زر الفتح
let openCustomer = null;

function renderCustomers() {
  const q = $("custSearch").value.trim().toLowerCase();
  const list = current.customers.filter((c) => !q || c.customer.toLowerCase().includes(q));
  const t = table(
    ["الزبون", "عدد القوائم", "القيمة", "الباقي (حسب الكشف)", "الباقي بعد التسديد", "تسديدات على الحساب", "صافي المديونية", "كشف الحساب"],
    list.map((c) => [c.customer, c.count, fmt(c.value), fmt(c.remaining), fmt(c.after), fmt(c.onAccount), fmt(c.net), ""])
  );
  t.querySelectorAll("tbody tr").forEach((tr, i) => {
    const b = document.createElement("button");
    b.className = "open-btn";
    b.textContent = "فتح";
    b.addEventListener("click", () => openStatement(list[i].customer, true));
    tr.lastChild.appendChild(b);
  });
  $("customers").innerHTML = "";
  $("customers").appendChild(t);
}
$("custSearch").addEventListener("input", () => current && renderCustomers());

// ---------------------------------------------------------------- كشف حساب الزبون (مستند واحد)
function openStatement(customer, scroll) {
  const st = customerStatement(current, current.payments, customer);
  if (st.rows.length === 0 && st.payments.length === 0) { closeStatement(); return; }
  openCustomer = customer;
  $("stTitle").textContent = "كشف حساب الزبون: " + customer;
  $("stCards").innerHTML = `
    <div class="card"><b>عدد القوائم</b><span>${st.rows.length}</span></div>
    <div class="card"><b>الباقي بعد التسديد</b><span>${fmt(st.totals.after)}</span></div>
    <div class="card"><b>تسديدات على الحساب</b><span>${fmt(st.onAccount)}</span></div>
    <div class="card"><b>صافي المديونية</b><span>${fmt(st.net)}</span></div>
    <div class="card"><b>القوائم المصفاة</b><span>${st.cleared}</span></div>`;

  const docsTable = table(STATEMENT_HEADERS, st.rows.map((r) => [
    r.invoice, r.type, r.date, r.due, fmt(r.value), fmt(r.returns), fmt(r.paid), fmt(r.remaining),
    fmt(r.newPaid), fmt(r.newDisc), fmt(r.after), r.status, r.note || ""]));
  docsTable.querySelectorAll("tbody tr").forEach((tr, i) => {
    const td = tr.children[11];
    td.className = "st-" + td.textContent.split(" ")[0];
    invoiceLinkCell(tr.children[0], st.rows[i].invoice);
  });
  const total = document.createElement("tr");
  total.className = "total";
  ["المجموع", "", "", "", fmt(st.totals.value), fmt(st.totals.returns), fmt(st.totals.paid), fmt(st.totals.remaining),
   fmt(st.totals.newPaid), fmt(st.totals.newDisc), fmt(st.totals.after), "", ""].forEach((v) => total.appendChild(cell(v)));
  docsTable.querySelector("tbody").appendChild(total);
  $("stDocs").innerHTML = "";
  $("stDocs").appendChild(docsTable);

  $("stPays").innerHTML = "";
  if (st.payments.length === 0) {
    $("stPays").innerHTML = "<p>لا توجد تسديدات مسجلة لهذا الزبون.</p>";
  } else {
    $("stPays").appendChild(table(PAYMENT_HEADERS, st.payments.map((p) => [
      p.date, p.invoice ?? "", p.receipt, fmt(p.paid), fmt(p.discount),
      p.counted ? "نعم" : "لا - ضمن الكشف", p.note || "", p.source || ""])));
  }
  $("statement").hidden = false;
  if (scroll) $("statement").scrollIntoView({ behavior: "smooth" });
}

function closeStatement() {
  openCustomer = null;
  $("statement").hidden = true;
}
$("stClose").addEventListener("click", closeStatement);

// ---------------------------------------------------------------- التصدير إلى Excel
async function xlsxLib() {
  return XLSX || (XLSX = await import(XLSX_CDN));
}

function safeFileName(name) {
  return String(name).replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 100) || "زبون";
}

// حفظ المصنف: تنزيل في المتصفح/ويندوز، أو مجلد التنزيلات في Android
function saveWorkbook(xl, wb, fileName) {
  wb.Workbook = { Views: [{ RTL: true }] };
  if (window.AndroidBridge) {
    window.AndroidBridge.saveFile(fileName, xl.write(wb, { type: "base64", bookType: "xlsx" }));
    return;
  }
  downloadBlob(new Blob([xl.write(wb, { type: "array", bookType: "xlsx" })],
    { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), fileName);
}

// رابط تنزيل باسم الملف الصحيح (يعمل في المتصفح وفي نسخة ويندوز)
function downloadBlob(blob, fileName) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

function statementSheet(xl, st) {
  const ws = xl.utils.aoa_to_sheet(statementRows(st, todayIso()));
  ws["!cols"] = [10, 22, 11, 11, 12, 9, 13, 13, 12, 11, 16, 14, 20].map((w) => ({ wch: w }));
  return ws;
}

// كشف زبون واحد في ملف واحد
$("stExport").addEventListener("click", async () => {
  if (!openCustomer) return;
  const xl = await xlsxLib();
  const st = customerStatement(current, current.payments, openCustomer);
  const wb = xl.utils.book_new();
  xl.utils.book_append_sheet(wb, statementSheet(xl, st), "كشف الحساب");
  saveWorkbook(xl, wb, `كشف حساب ${safeFileName(openCustomer)} ${todayIso()}.xlsx`);
});

// كل الزبائن في ملف واحد: ورقة ملخص + ورقة لكل زبون
$("exportAllBtn").addEventListener("click", async () => {
  if (!current) return;
  const xl = await xlsxLib();
  const wb = xl.utils.book_new();
  const used = new Set(["ملخص الزبائن"]);
  const summary = [["الزبون", "عدد القوائم", "القيمة", "الباقي حسب الكشف", "الباقي بعد التسديد", "تسديدات على الحساب", "صافي المديونية", "اسم الورقة"]];
  const sheets = [];
  for (const c of current.customers) {
    const st = customerStatement(current, current.payments, c.customer);
    const name = sheetName(c.customer, used);
    sheets.push([name, statementSheet(xl, st)]);
    summary.push([c.customer, c.count, c.value, c.remaining, c.after, c.onAccount, c.net, name]);
  }
  const sws = xl.utils.aoa_to_sheet(summary);
  sws["!cols"] = [40, 10, 14, 14, 14, 14, 14, 30].map((w) => ({ wch: w }));
  xl.utils.book_append_sheet(wb, sws, "ملخص الزبائن");
  for (const [name, ws] of sheets) xl.utils.book_append_sheet(wb, ws, name);
  saveWorkbook(xl, wb, `كشوف كل الزبائن ${todayIso()}.xlsx`);
});

// الملخص العام (القوائم + الزبائن)
$("exportBtn").addEventListener("click", async () => {
  if (!current) return;
  const xl = await xlsxLib();
  const wb = xl.utils.book_new();
  const docsRows = [["رقم السند", "الزبون", "التاريخ", "الاستحقاق", "القيمة", "مرتجع", "المسدد", "الباقي", "تسديد جديد", "خصم جديد", "الباقي بعد التسديد والخصم", "الحالة"],
    ...current.rows.map((r) => [r.invoice, r.customer, r.date, r.due, r.value, r.returns, r.paid, r.remaining, r.newPaid, r.newDisc, r.after, r.status])];
  xl.utils.book_append_sheet(wb, xl.utils.aoa_to_sheet(docsRows), "القوائم");
  const custRows = [["الزبون", "عدد القوائم", "القيمة", "الباقي حسب الكشف", "الباقي بعد التسديد", "تسديدات على الحساب", "صافي المديونية"],
    ...current.customers.map((c) => [c.customer, c.count, c.value, c.remaining, c.after, c.onAccount, c.net])];
  xl.utils.book_append_sheet(wb, xl.utils.aoa_to_sheet(custRows), "الزبائن");
  saveWorkbook(xl, wb, `ملخص المديونية ${todayIso()}.xlsx`);
});

// ---------------------------------------------------------------- التصدير إلى PDF / الطباعة
// يُستخدم محرك الطباعة الأصلي في كل منصة، فيبقى النص العربي سليماً وقابلاً للنسخ:
//  - ويندوز (EXE): البرنامج يحفظ PDF مباشرة بعد اختيار مكان الحفظ.
//  - Android: نافذة الطباعة في النظام مع خيار "حفظ كـ PDF".
//  - المتصفح: نافذة الطباعة مع خيار "Save as PDF".
const isWindowsApp = () => !!(window.chrome && window.chrome.webview);
const isAndroidApp = () => !!(window.AndroidBridge && window.AndroidBridge.printPdf);
let printBusy = false;

function preparePrint(pages) {
  const area = $("printArea");
  area.innerHTML = "";
  pages.forEach((p) => area.appendChild(p));
  document.body.classList.add("print-mode");
}

function endPrint() {
  document.body.classList.remove("print-mode");
  $("printArea").innerHTML = "";
  printBusy = false;
}
window.addEventListener("afterprint", () => { if (!isWindowsApp() && !isAndroidApp()) endPrint(); });

async function exportPdf(pages, fileName) {
  if (printBusy) return;
  printBusy = true;
  preparePrint(pages);
  await new Promise((r) => requestAnimationFrame(() => r()));
  if (isWindowsApp()) {
    await new Promise((resolve) => {
      const onMsg = (ev) => {
        if (ev.data && ev.data.action === "pdfDone") {
          window.chrome.webview.removeEventListener("message", onMsg);
          resolve();
        }
      };
      window.chrome.webview.addEventListener("message", onMsg);
      window.chrome.webview.postMessage({ action: "pdf", fileName });
    });
    endPrint();
  } else if (isAndroidApp()) {
    // نافذة الطباعة تفتح فوق التطبيق؛ يُمسح المحتوى عند العودة إليه
    const back = () => {
      if (document.visibilityState === "visible") {
        document.removeEventListener("visibilitychange", back);
        endPrint();
      }
    };
    setTimeout(() => document.addEventListener("visibilitychange", back), 500);
    window.AndroidBridge.printPdf(fileName.replace(/\.pdf$/i, ""));
  } else {
    window.print();
  }
}

function printPages(pages) {
  if (printBusy) return;
  printBusy = true;
  preparePrint(pages);
  requestAnimationFrame(() => {
    window.print();
    if (isWindowsApp()) endPrint();   // في ويندوز تنتهي window.print بعد إغلاق النافذة
  });
}

function el(tag, text, cls) {
  const e = document.createElement(tag);
  if (text !== undefined) e.textContent = text;
  if (cls) e.className = cls;
  return e;
}

// صفحة PDF لزبون واحد: العنوان + ملخص + القوائم + تفاصيل التسديد
function statementPage(st) {
  const page = el("div", undefined, "pdf-page");
  page.dir = "rtl";
  // النص العربي والإنجليزي/الأرقام في عناصر منفصلة حتى لا تختلط علامات الترقيم عند الرسم
  page.appendChild(el("h2", "كشف حساب الزبون"));
  const name = el("div", st.customer, "pdf-name");
  name.dir = "rtl";
  page.appendChild(name);
  const meta = table(["تاريخ الإنشاء", "الإصدار"], [[todayIso(), APP_VERSION]]);
  meta.classList.add("pdf-meta");
  meta.style.width = "auto";
  page.appendChild(meta);

  const sum = table(["عدد القوائم", "الباقي بعد التسديد", "تسديدات على الحساب", "صافي المديونية", "القوائم المصفاة"],
    [[st.rows.length, fmt(st.totals.after), fmt(st.onAccount), fmt(st.net), st.cleared]]);
  sum.classList.add("pdf-summary");
  page.appendChild(sum);

  page.appendChild(el("h3", "القوائم"));
  const docs = table(STATEMENT_HEADERS, st.rows.map((r) => [
    r.invoice, r.type, r.date, r.due, fmt(r.value), fmt(r.returns), fmt(r.paid), fmt(r.remaining),
    fmt(r.newPaid), fmt(r.newDisc), fmt(r.after), r.status, r.note || ""]));
  docs.querySelectorAll("tbody tr").forEach((tr) => {
    const td = tr.children[11];
    td.className = "st-" + td.textContent.split(" ")[0];
    [0, 2, 3, 4, 5, 6, 7, 8, 9, 10].forEach((k) => tr.children[k].classList.add("nowrap"));
  });
  const total = el("tr", undefined, "total");
  ["المجموع", "", "", "", fmt(st.totals.value), fmt(st.totals.returns), fmt(st.totals.paid), fmt(st.totals.remaining),
   fmt(st.totals.newPaid), fmt(st.totals.newDisc), fmt(st.totals.after), "", ""].forEach((v) => total.appendChild(cell(v)));
  docs.querySelector("tbody").appendChild(total);
  page.appendChild(docs);

  page.appendChild(el("h3", "تفاصيل التسديد"));
  if (st.payments.length === 0) {
    page.appendChild(el("p", "لا توجد تسديدات مسجلة لهذا الزبون."));
  } else {
    page.appendChild(table(PAYMENT_HEADERS, st.payments.map((p) => [
      p.date, p.invoice ?? "", p.receipt, fmt(p.paid), fmt(p.discount),
      p.counted ? "نعم" : "لا - ضمن الكشف", p.note || "", p.source || ""])));
  }
  return page;
}

async function withBusy(btn, fn) {
  const label = btn.textContent;
  btn.disabled = true;
  btn.textContent = "جارٍ التجهيز...";
  try {
    await fn();
  } catch (err) {
    alert("تعذر إنشاء ملف PDF: " + err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = label;
  }
}

$("stPdf").addEventListener("click", () => withBusy($("stPdf"), async () => {
  if (!openCustomer) return;
  const st = customerStatement(current, current.payments, openCustomer);
  await exportPdf([statementPage(st)], `كشف حساب ${safeFileName(openCustomer)} ${todayIso()}.pdf`);
}));

$("exportAllPdfBtn").addEventListener("click", () => withBusy($("exportAllPdfBtn"), async () => {
  if (!current || current.customers.length === 0) return;
  const pages = current.customers.map((c) => statementPage(customerStatement(current, current.payments, c.customer)));
  await exportPdf(pages, `كشوف كل الزبائن ${todayIso()}.pdf`);
}));

$("stPrint").addEventListener("click", () => {
  if (!openCustomer) return;
  printPages([statementPage(customerStatement(current, current.payments, openCustomer))]);
});
if (isAndroidApp()) $("stPrint").hidden = true;   // في Android زر PDF يفتح نافذة الطباعة نفسها

// ---------------------------------------------------------------- القوائم المستحقة (مضى عليها شهر أو أكثر)
$("odDate").value = todayIso();
function overdueReport() {
  const ref = $("odDate").value || todayIso();
  const months = Math.max(1, Math.min(24, parseInt($("odMonths").value, 10) || 1));
  return overdueInvoices(current, ref, months);
}
const periodText = (m) => (m === 1 ? "شهر" : m === 2 ? "شهرين" : `${m} أشهر`);

function renderOverdue() {
  if (!current) return;
  const rep = overdueReport();
  $("odSummary").textContent = rep.count === 0
    ? `لا توجد قوائم مستحقة مضى عليها ${periodText(rep.months)} أو أكثر حتى ${rep.refDate}.`
    : `${rep.count} قائمة مستحقة لدى ${rep.groups.length} زبون، المجموع ${fmt(rep.total)} (مضى عليها ${periodText(rep.months)} أو أكثر حتى ${rep.refDate})`;
  $("odPdf").disabled = rep.count === 0;
  $("odTable").innerHTML = "";
  if (rep.count === 0) return;

  const t = table(["الزبون", ...OVERDUE_HEADERS], []);
  const tb = t.querySelector("tbody");
  for (const g of rep.groups) {
    const head = el("tr", undefined, "group");
    const td = el("td");
    td.colSpan = OVERDUE_HEADERS.length + 1;
    td.appendChild(el("span", `${g.customer}  (${g.rows.length} قائمة)`));
    const b = el("button", "PDF لهذا الزبون", "small-pdf");
    b.addEventListener("click", () => withBusy(b, () => exportPdf([overduePage(rep, [g])],
      `القوائم المستحقة - ${safeFileName(g.customer)} - ${rep.refDate}.pdf`)));
    td.appendChild(b);
    head.appendChild(td);
    tb.appendChild(head);
    for (const r of g.rows) {
      const tr = el("tr");
      ["", r.invoice, r.date, r.due || "", r.ageDays, fmt(r.after), r.status].forEach((v) => tr.appendChild(cell(v)));
      tb.appendChild(tr);
    }
    const tot = el("tr", undefined, "total");
    ["", "مجموع الزبون", "", "", "", fmt(g.total), ""].forEach((v) => tot.appendChild(cell(v)));
    tb.appendChild(tot);
  }
  const grand = el("tr", undefined, "total");
  ["المجموع الكلي", rep.count + " قائمة", "", "", "", fmt(rep.total), ""].forEach((v) => grand.appendChild(cell(v)));
  tb.appendChild(grand);
  $("odTable").appendChild(t);
}
$("odDate").addEventListener("change", renderOverdue);
$("odMonths").addEventListener("input", renderOverdue);

// صفحة PDF: عنوان + بيانات التقرير + لكل زبون اسمه وأرقام قوائمه المستحقة
function overduePage(rep, groups) {
  const page = el("div", undefined, "pdf-page");
  page.dir = "rtl";
  page.appendChild(el("h2", "القوائم المستحقة التي مضى على تاريخها " + periodText(rep.months) + " أو أكثر"));
  const count = groups.reduce((a, g) => a + g.rows.length, 0);
  const total = groups.reduce((a, g) => a + g.total, 0);
  const meta = table(["التاريخ المرجعي", "عدد الزبائن", "عدد القوائم", "المجموع المستحق", "تاريخ الإنشاء", "الإصدار"],
    [[rep.refDate, groups.length, count, fmt(total), todayIso(), APP_VERSION]]);
  meta.classList.add("pdf-summary");
  page.appendChild(meta);
  for (const g of groups) {
    const h = el("h3", g.customer);
    h.dir = "rtl";
    page.appendChild(h);
    const t = table(OVERDUE_HEADERS, g.rows.map((r) => [r.invoice, r.date, r.due || "", r.ageDays, fmt(r.after), r.status]));
    t.querySelectorAll("tbody tr").forEach((tr) => [0, 1, 2, 3, 4].forEach((k) => tr.children[k].classList.add("nowrap")));
    const tot = el("tr", undefined, "total");
    ["مجموع الزبون", "", "", "", fmt(g.total), ""].forEach((v) => tot.appendChild(cell(v)));
    t.querySelector("tbody").appendChild(tot);
    page.appendChild(t);
  }
  return page;
}

$("odPdf").addEventListener("click", () => withBusy($("odPdf"), async () => {
  const rep = overdueReport();
  if (rep.count === 0) return;
  await exportPdf([overduePage(rep, rep.groups)], `القوائم المستحقة ${rep.refDate}.pdf`);
}));

// ---------------------------------------------------------------- الفواتير وتفاصيلها
// رقم الفاتورة في الجداول يصبح رابطاً إن وُجدت تفاصيلها
function invoiceLinkCell(td, no) {
  if (!current.invoices || !current.invoices.has(Number(no))) return;
  td.textContent = "";
  const b = el("button", String(no), "inv-link");
  b.title = "عرض تفاصيل الفاتورة";
  b.addEventListener("click", () => openInvoice(Number(no), true));
  td.appendChild(b);
}

function docOf(no) {
  return current.rows.find((r) => r.invoice === Number(no)) || null;
}

function itemsTable(inv) {
  const t = table(ITEM_HEADERS, inv.items.map((it, i) => {
    const r = itemRow(it, i);
    return r.map((v, k) => ([8, 9, 10].includes(k) ? fmt(v) : v));
  }));
  const tot = el("tr", undefined, "total");
  ["", "", "مجموع الفاتورة", "", "", inv.items.reduce((a, it) => a + it.qty, 0),
   inv.items.reduce((a, it) => a + it.gifts, 0), "", "", "", fmt(inv.total)].forEach((v) => tot.appendChild(cell(v)));
  t.querySelector("tbody").appendChild(tot);
  return t;
}

function invoiceHeadTable(inv) {
  const link = invoiceLink(inv, docOf(inv.invoice));
  const t = table(["رقم الفاتورة", "التاريخ", "الزبون", "النوع", "طريقة الدفع", "البيان", "الإجمالي", "الربط مع الكشف"],
    [[inv.invoice, inv.date, inv.customer, inv.type, inv.pay, inv.note || "", fmt(inv.total), link.status]]);
  const st = t.querySelector("tbody tr").lastChild;
  st.className = link.ok === true ? "ok-link" : link.ok === false ? "bad-link" : "";
  return t;
}

let openInvoiceNo = null;
function openInvoice(no, scroll) {
  const inv = current.invoices.get(Number(no));
  if (!inv) return;
  openInvoiceNo = Number(no);
  $("invTitle").textContent = "فاتورة رقم " + no;
  $("invHead").innerHTML = "";
  $("invHead").appendChild(invoiceHeadTable(inv));
  $("invItems").innerHTML = "";
  $("invItems").appendChild(itemsTable(inv));
  $("invoicePanel").hidden = false;
  if (scroll) $("invoicePanel").scrollIntoView({ behavior: "smooth" });
}
$("invClose").addEventListener("click", () => { openInvoiceNo = null; $("invoicePanel").hidden = true; });

// صفحة PDF لفاتورة واحدة
function invoicePage(inv) {
  const page = el("div", undefined, "pdf-page");
  page.dir = "rtl";
  page.appendChild(el("h2", "فاتورة رقم " + inv.invoice));
  const name = el("div", inv.customer, "pdf-name");
  name.dir = "rtl";
  page.appendChild(name);
  page.appendChild(invoiceHeadTable(inv));
  page.appendChild(el("h3", "المواد"));
  const t = itemsTable(inv);
  t.querySelectorAll("tbody tr").forEach((tr) => [0, 3, 5, 6, 8, 9, 10].forEach((k) => tr.children[k] && tr.children[k].classList.add("nowrap")));
  page.appendChild(t);
  return page;
}

$("invPdf").addEventListener("click", () => withBusy($("invPdf"), async () => {
  const inv = current.invoices.get(openInvoiceNo);
  if (!inv) return;
  await exportPdf([invoicePage(inv)], `فاتورة ${inv.invoice} - ${safeFileName(inv.customer)}.pdf`);
}));

// قسم الفواتير: اختيار زبون ثم عرض كل فاتورة لوحدها
function invoicesOf(customer) {
  return groupInvoicesByCustomer([...current.invoices.values()]).find(([c]) => c === customer)?.[1] || [];
}

function renderInvoices() {
  if (!current) return;
  const all = [...current.invoices.values()];
  const groups = groupInvoicesByCustomer(all);
  $("invCustomerList").innerHTML = "";
  for (const [c] of groups) {
    const o = document.createElement("option");
    o.value = c;
    $("invCustomerList").appendChild(o);
  }
  $("invAllXlsx").disabled = all.length === 0;
  if (current.invoiceError) {
    $("invSummary").textContent = current.invoiceError;
  } else if (all.length === 0) {
    $("invSummary").textContent = "لم تُستورد تفاصيل الفواتير بعد. اختر ملف تفاصيل الفواتير من قسم الاستيراد.";
  }
  showCustomerInvoices();
}

function showCustomerInvoices() {
  const customer = $("invCustomer").value.trim();
  const list = invoicesOf(customer);
  $("invList").innerHTML = "";
  $("invCustPdf").disabled = list.length === 0;
  $("invCustXlsx").disabled = list.length === 0;
  const all = current.invoices.size;
  if (current.invoiceError || all === 0) return;
  if (list.length === 0) {
    $("invSummary").textContent = `${all} فاتورة لدى ${groupInvoicesByCustomer([...current.invoices.values()]).length} زبون. اختر زبوناً لعرض فواتيره.`;
    return;
  }
  // اسم الزبون معزول (bdi) حتى لا يختلط ترتيب الأحرف اللاتينية بالنص العربي
  $("invSummary").textContent = "";
  $("invSummary").appendChild(el("bdi", customer));
  $("invSummary").appendChild(document.createTextNode(` — ${list.length} فاتورة، المجموع ${fmt(list.reduce((a, x) => a + x.total, 0))}`));
  for (const inv of list) {
    const card = el("div", undefined, "inv-card");
    const head = el("div", undefined, "inv-head");
    head.appendChild(el("span", "فاتورة رقم " + inv.invoice, "inv-no"));
    head.appendChild(el("span", "التاريخ: " + (inv.date || "")));
    head.appendChild(el("span", "طريقة الدفع: " + inv.pay));
    head.appendChild(el("span", "الإجمالي: " + fmt(inv.total)));
    const link = invoiceLink(inv, docOf(inv.invoice));
    head.appendChild(el("span", link.status, link.ok === true ? "ok-link" : link.ok === false ? "bad-link" : ""));
    if (inv.note) head.appendChild(el("span", "البيان: " + inv.note));
    card.appendChild(head);
    const wrap = el("div", undefined, "table-wrap");
    wrap.appendChild(itemsTable(inv));
    card.appendChild(wrap);
    $("invList").appendChild(card);
  }
}
$("invCustomer").addEventListener("input", showCustomerInvoices);
$("invNumber").addEventListener("change", () => {
  const no = parseInt($("invNumber").value, 10);
  if (!current.invoices.has(no)) {
    alert("لا توجد تفاصيل للفاتورة رقم " + $("invNumber").value);
    return;
  }
  openInvoice(no, true);
});

$("invCustPdf").addEventListener("click", () => withBusy($("invCustPdf"), async () => {
  const customer = $("invCustomer").value.trim();
  const list = invoicesOf(customer);
  if (list.length === 0) return;
  await exportPdf(list.map(invoicePage), `فواتير ${safeFileName(customer)} ${todayIso()}.pdf`);
}));

function invoicesSheet(xl, customer, list) {
  const ws = xl.utils.aoa_to_sheet(customerInvoicesRows(customer, list));
  ws["!cols"] = [6, 18, 34, 13, 13, 8, 8, 8, 10, 8, 13].map((w) => ({ wch: w }));
  return ws;
}

$("invCustXlsx").addEventListener("click", async () => {
  const customer = $("invCustomer").value.trim();
  const list = invoicesOf(customer);
  if (list.length === 0) return;
  const xl = await xlsxLib();
  const wb = xl.utils.book_new();
  xl.utils.book_append_sheet(wb, invoicesSheet(xl, customer, list), "الفواتير");
  saveWorkbook(xl, wb, `فواتير ${safeFileName(customer)} ${todayIso()}.xlsx`);
});

$("invAllXlsx").addEventListener("click", async () => {
  const all = [...current.invoices.values()];
  if (all.length === 0) return;
  const xl = await xlsxLib();
  const wb = xl.utils.book_new();
  const used = new Set(["ملخص الزبائن", "الفواتير", "التفاصيل"]);
  const groups = groupInvoicesByCustomer(all);
  const summary = [["#", "الزبون", "عدد الفواتير", "عدد المواد", "المجموع", "أول فاتورة", "آخر فاتورة", "اسم الورقة"]];
  const sheets = groups.map(([c, list], i) => {
    const name = sheetName(c, used);
    summary.push([i + 1, c, list.length, list.reduce((a, x) => a + x.items.length, 0),
      list.reduce((a, x) => a + x.total, 0), list[0].date, list[list.length - 1].date, name]);
    return [name, invoicesSheet(xl, c, list)];
  });
  const sorted = [...all].sort((a, b) => a.invoice - b.invoice);
  xl.utils.book_append_sheet(wb, xl.utils.aoa_to_sheet(summary), "ملخص الزبائن");
  xl.utils.book_append_sheet(wb, xl.utils.aoa_to_sheet([
    ["رقم الفاتورة", "التاريخ", "الزبون", "النوع", "طريقة الدفع", "عدد المواد", "الإجمالي", "البيان"],
    ...sorted.map((x) => [x.invoice, x.date, x.customer, x.type, x.pay, x.items.length, x.total, x.note])]), "الفواتير");
  xl.utils.book_append_sheet(wb, xl.utils.aoa_to_sheet([
    ["رقم الفاتورة", "التاريخ", "الزبون", ...ITEM_HEADERS.slice(1)],
    ...sorted.flatMap((x) => x.items.map((it, i) => [x.invoice, x.date, x.customer, ...itemRow(it, i).slice(1)]))]), "التفاصيل");
  for (const [name, ws] of sheets) xl.utils.book_append_sheet(wb, ws, name);
  saveWorkbook(xl, wb, `الفواتير مع التفاصيل ${todayIso()}.xlsx`);
});

// استيراد ملف تفاصيل الفواتير إلى Firestore (مجموعة invoices، مستند لكل فاتورة)
$("detImportBtn").addEventListener("click", async () => {
  const f = $("detFile").files[0];
  if (!f) { alert("اختر ملف تفاصيل الفواتير أولاً"); return; }
  $("log").textContent = "";
  $("detImportBtn").disabled = true;
  try {
    const sheets = await sheetRowsOf(f);
    const sheet = sheets.find((x) => isInvoiceDetailsSheet(x.rows));
    if (!sheet) throw new Error("الملف لا يطابق قالب تفاصيل الفواتير (رقم الفاتورة / المادة / الاجمالي).");
    const invoices = parseInvoiceDetailsSheet(sheet.rows);
    // إن وُجدت ورقة رؤوس (مثل "الفواتير" في ملف التصدير) تُؤخذ منها طريقة الدفع والإجمالي
    for (const other of sheets) {
      if (other === sheet) continue;
      const headers = parseInvoiceHeadersSheet(other.rows);
      if (headers) { mergeInvoiceHeaders(invoices, headers); break; }
    }
    const items = invoices.reduce((a, x) => a + x.items.length, 0);
    log(`تم قراءة ${invoices.length} فاتورة و ${items} مادة من "${f.name}"`);
    const bad = invoices.filter((x) => !x.balanced);
    if (bad.length) log(`⚠ ${bad.length} فاتورة مجموع موادها لا يساوي إجماليها: ${bad.slice(0, 10).map((x) => x.invoice).join("، ")}`);
    for (let k = 0; k < invoices.length; k += 400) {
      const batch = writeBatch(db);
      for (const inv of invoices.slice(k, k + 400)) {
        batch.set(doc(db, "invoices", String(inv.invoice)), {
          invoice: inv.invoice, type: inv.type, date: inv.date, customer: inv.customer, pay: inv.pay,
          total: inv.total, note: inv.note, items: inv.items, itemsTotal: inv.itemsTotal, balanced: inv.balanced,
          source: f.name, imported: todayIso(),
        });
      }
      await batch.commit();
    }
    const linked = invoices.filter((x) => invoiceLink(x, docOf(x.invoice)).ok === true).length;
    log(`تم الحفظ. الفواتير المطابقة لسطور الكشف: ${linked} من ${invoices.length}`);
    await refresh();
  } catch (err) {
    log("خطأ: " + (err.code === "permission-denied"
      ? "Firestore رفض الحفظ. انشر قواعد Firestore المحدّثة (فيها مجموعة invoices) ثم أعد المحاولة."
      : err.message));
  } finally {
    $("detImportBtn").disabled = false;
  }
});

// ---------------------------------------------------------------- الربط مع دفتر الحسابات
let ledger = null;   // { file, rows, headerRow, map, preview }

function ledgerNames() {
  const set = new Set(current.rows.map((r) => r.customer));
  if (current.invoices) for (const inv of current.invoices.values()) set.add(inv.customer);
  return [...set];
}

// تسديد موجود بنفس الزبون/القائمة والتاريخ والمبلغ = مكرر محتمل
function probableDuplicate(p) {
  return current.payments.some((q) =>
    q.date === p.date && Math.abs((q.paid || 0) - p.paid) < 0.5 &&
    ((p.invoice !== null && q.invoice === p.invoice) ||
     (p.invoice === null && (q.invoice === null || q.invoice === undefined) && q.customer === p.customer)) &&
    !String(q.source || "").startsWith("دفتر الحسابات"));
}

function renderLedgerMap() {
  const headers = (ledger.rows[ledger.headerRow] || []).map((h, i) => String(h || "").trim() || `عمود ${i + 1}`);
  $("lgMap").innerHTML = "";
  for (const [key, f] of Object.entries(LEDGER_FIELDS)) {
    const lab = el("label", f.label);
    const sel = document.createElement("select");
    sel.dataset.key = key;
    sel.appendChild(new Option("— غير موجود —", "-1"));
    headers.forEach((h, i) => sel.appendChild(new Option(h, String(i))));
    sel.value = String(ledger.map[key] ?? -1);
    sel.addEventListener("change", () => {
      const v = parseInt(sel.value, 10);
      if (v < 0) delete ledger.map[key]; else ledger.map[key] = v;
      renderLedgerPreview();
    });
    lab.appendChild(sel);
    $("lgMap").appendChild(lab);
  }
  $("lgMapBox").hidden = false;
}

function renderLedgerPreview() {
  $("lgPreview").innerHTML = "";
  if (ledger.map.customer === undefined || (ledger.map.credit === undefined && ledger.map.amount === undefined)) {
    $("lgSummary").textContent = "اختر عمود اسم الزبون، وعمود \"له\" أو عمود المبلغ.";
    $("lgSave").hidden = true;
    return;
  }
  const entries = parseLedgerRows(ledger.rows, ledger.headerRow, ledger.map);
  const docsBy = new Map(current.rows.map((r) => [r.invoice, r]));
  const preview = ledgerPayments(entries, ledgerNames(), docsBy, ledger.file);
  for (const p of preview) {
    p.duplicate = p.customer ? probableDuplicate(p) : false;
    if (p.duplicate) p.status = "تسديد مكرر محتمل (موجود مسبقاً)";
  }
  ledger.preview = preview;
  const ok = preview.filter((p) => p.customer && !p.duplicate);
  $("lgSummary").textContent = `${entries.length} حركة في الملف، منها ${preview.length} تسديد (له). ` +
    `جاهز للحفظ: ${ok.length} بمجموع ${fmt(ok.reduce((a, p) => a + p.paid, 0))}. ` +
    `زبائن غير معروفين: ${preview.filter((p) => !p.customer).length}، مكرر محتمل: ${preview.filter((p) => p.duplicate).length}.`;
  const t = table(["التاريخ", "الاسم في الدفتر", "الزبون في البرنامج", "المبلغ", "البيان", "الحالة"],
    preview.map((p) => [p.date || "", p.ledgerName, p.customer || "—", fmt(p.paid), p.note.replace(/^دفتر الحسابات: ?/, ""), p.status]));
  t.querySelectorAll("tbody tr").forEach((tr, i) => {
    const p = preview[i];
    tr.lastChild.className = !p.customer || p.duplicate ? "bad-link" : "ok-link";
  });
  $("lgPreview").appendChild(t);
  $("lgSave").hidden = ok.length === 0;
}

$("lgRead").addEventListener("click", async () => {
  const f = $("lgFile").files[0];
  if (!f) { alert("اختر ملف دفتر الحسابات أولاً"); return; }
  try {
    if (!XLSX) XLSX = await import(XLSX_CDN);
    const sheets = await sheetRowsOf(f);
    // الورقة التي تحتوي عمود الاسم وعمود له/المبلغ، وإلا الأولى
    let pick = sheets[0], det = detectLedgerColumns(sheets[0].rows);
    for (const sh of sheets) {
      const d = detectLedgerColumns(sh.rows);
      if (d.map.customer !== undefined) { pick = sh; det = d; break; }
    }
    ledger = { file: f.name, rows: pick.rows, headerRow: det.headerRow, map: { ...det.map }, preview: [] };
    renderLedgerMap();
    renderLedgerPreview();
  } catch (err) {
    $("lgSummary").textContent = "تعذر قراءة الملف: " + err.message;
  }
});

$("lgSave").addEventListener("click", async () => {
  const ok = (ledger?.preview || []).filter((p) => p.customer && !p.duplicate);
  if (ok.length === 0) return;
  if (!confirm(`حفظ ${ok.length} تسديد من دفتر الحسابات بمجموع ${fmt(ok.reduce((a, p) => a + p.paid, 0))}؟`)) return;
  $("lgSave").disabled = true;
  try {
    const existing = new Set((await getDocs(collection(db, "payments"))).docs.map((x) => x.id));
    const batch = writeBatch(db);
    let added = 0;
    for (const p of ok) {
      const id = await sha256Hex(p.basis);
      if (existing.has(id)) continue;
      added++;
      batch.set(doc(db, "payments", id), {
        invoice: p.invoice, customer: p.customer, date: p.date, receipt: "", paid: p.paid, discount: 0,
        note: p.note, source: p.source, imported: todayIso(),
      });
    }
    await batch.commit();
    $("lgSummary").textContent = `تم حفظ ${added} تسديد جديد من دفتر الحسابات` +
      (ok.length - added ? `، و ${ok.length - added} محفوظة مسبقاً (لم تتكرر).` : ".");
    $("lgPreview").innerHTML = "";
    $("lgSave").hidden = true;
    await refresh();
  } catch (err) {
    $("lgSummary").textContent = "تعذر الحفظ: " + err.message;
  } finally {
    $("lgSave").disabled = false;
  }
});

// من البرنامج إلى الدفتر: حركات كل زبون (عليه / له / الرصيد) + الأرصدة
$("lgExport").addEventListener("click", async () => {
  if (!current) return;
  const xl = await xlsxLib();
  const groups = ledgerExport(current);
  const moves = [["الاسم", "التاريخ", "البيان", "عليه", "له", "الرصيد"]];
  for (const g of groups) for (const m of g.moves) moves.push([g.customer, m.date || "", m.note, m.debit || "", m.credit || "", m.balance]);
  const balances = [["الاسم", "الرصيد (عليه)"], ...groups.map((g) => [g.customer, g.balance])];
  const wb = xl.utils.book_new();
  const ws1 = xl.utils.aoa_to_sheet(moves);
  ws1["!cols"] = [44, 12, 40, 14, 14, 15].map((w) => ({ wch: w }));
  const ws2 = xl.utils.aoa_to_sheet(balances);
  ws2["!cols"] = [44, 16].map((w) => ({ wch: w }));
  xl.utils.book_append_sheet(wb, ws1, "الحركات");
  xl.utils.book_append_sheet(wb, ws2, "الأرصدة");
  saveWorkbook(xl, wb, `دفتر الحسابات - تصدير ${todayIso()}.xlsx`);
});
