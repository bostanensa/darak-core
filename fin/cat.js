// Darak's customers and product catalogue, managed from the finance page. Moved from the operations page on 2026-12-20:
// the same screens and the same operations api, so orders, the bot and Salla still read the one products and customers tables.
// It signs in with the platform session this browser already holds (an email allowed both spaces).
"use strict";
(() => {
const API = "https://cpnrvasipnjylkbfftjg.supabase.co/functions/v1/api";
const REG = "?forceFunctionRegion=eu-central-1";
const $ = (s, r = document) => r.querySelector(s);
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const EN = (() => { try { return localStorage.getItem("darak_ops_lang") === "en"; } catch { return false; } })();
const L = (ar, en) => (EN ? en : ar);
const pl = (n, one, many) => `${n} ${Number(n) === 1 ? one : many}`;
const secName = (s) => (EN && s?.name_en) || s?.name_ar || "";
const prodName = (p) => (EN && p?.name_en) || p?.name_ar || "";
const STATUS = { new: L("جديد", "New"), awaiting_payment: L("بانتظار التأكيد", "Awaiting confirmation"), scheduled: L("مؤكد", "Confirmed"), onway: L("في الطريق", "On the way"), arrived: L("وصل الفريق", "Team on site"), done: L("منتهي", "Completed"), cancelled: L("ملغي", "Cancelled") };
const PLAN = { garden: L("العناية بالحديقة", "Garden care"), pest: L("مكافحة الآفات", "Pest control") };
const DAYS = [L("الأحد", "Sunday"), L("الاثنين", "Monday"), L("الثلاثاء", "Tuesday"), L("الأربعاء", "Wednesday"), L("الخميس", "Thursday"), L("الجمعة", "Friday"), L("السبت", "Saturday")];
const HOME = "darak";
const ARROW = L("←", "→");
const enDigits = (v) => (typeof v === "string" ? v.replace(/[٠-٩]/g, (c) => "٠١٢٣٤٥٦٧٨٩".indexOf(c)).replace(/[۰-۹]/g, (c) => "۰۱۲۳۴۵۶۷۸۹".indexOf(c)) : Array.isArray(v) ? v.map(enDigits) : v && typeof v === "object" ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, enDigits(x)])) : v);
const today = () => new Date(Date.now() + 3 * 3600000).toISOString().slice(0, 10);
const localPhone = (p) => (String(p || "").startsWith("966") ? "0" + String(p).slice(3) : String(p || ""));
const stLabel = (v) => (v.kind === "purchase" && v.status === "done" ? L("اشتراك مفعّل", "Subscription active") : STATUS[v.status] || v.status);
const svcQ = (x) => `${x.service || ""}${Number(x.qty) > 1 ? ` × ${x.qty}` : ""}`;
function dayLabel(d) {
  if (!d) return L("بدون موعد", "No appointment");
  const t = today();
  const diff = Math.round((Date.parse(d) - Date.parse(t)) / 86400000);
  const name = DAYS[new Date(d + "T12:00:00Z").getUTCDay()];
  const pre = diff === 0 ? L("اليوم، ", "Today, ") : diff === 1 ? L("بكرة، ", "Tomorrow, ") : diff === -1 ? L("أمس، ", "Yesterday, ") : "";
  return `${pre}${name} ${d.slice(8)}/${d.slice(5, 7)}`;
}
function time12(t) {
  if (!t) return "—";
  const [h, m] = t.split(":").map(Number);
  return `${((h + 11) % 12) + 1}:${String(m).padStart(2, "0")} ${h < 12 ? L("ص", "am") : L("م", "pm")}`;
}
// the Excel tool is fetched only when the template or an import needs it (it is large)
let xlsxP = null;
const xlsx = () => window.XLSX ? Promise.resolve(true) : (xlsxP ??= new Promise((ok) => { const sc = document.createElement("script"); sc.src = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"; sc.onload = () => ok(true); sc.onerror = () => { xlsxP = null; ok(false); }; document.head.appendChild(sc); }));
const toast = (t) => (window.toast ? window.toast(t) : alert(t));
// the operations api (and its reminder panel for the chat), with the session this browser holds
async function api(op, args = {}) {
  let token = "";
  try { token = localStorage.getItem("darak_ops_t") || ""; } catch { /* no session */ }
  let r;
  try {
    r = await fetch((op === "customers.chat" ? API.replace(/\/api$/, "/remindpanel") : API) + REG, { method: "POST", headers: { "content-type": "text/plain;charset=UTF-8" }, body: JSON.stringify({ op, ...enDigits(args), token }) });
  } catch { return { ok: false, error: L("تعذر الاتصال. تحقق من الإنترنت وحاول مرة ثانية.", "Unable to connect. Check the internet and try again.") }; }
  if (r.status === 401) return { ok: false, error: L("انتهت الجلسة. افتح منصة العمليات وسجّل دخول ثم ارجع.", "The session ended. Sign in on the operations page, then come back.") };
  return r.json().catch(() => ({ ok: false, error: L("رد غير مفهوم من الخادم", "The server returned an unexpected response") }));
}
// the catalogue this module works with: sections, products and brands, read once and again after a save
const O = { sections: [], products: [], brands: [], customers: [], custFilter: "all", custSort: "last", custQ: "", ready: null };
async function load(force) {
  if (O.ready && !force) return O.ready;
  O.ready = api("boot").then((r) => { if (r.ok) Object.assign(O, { sections: r.sections || [], products: r.products || [], brands: r.brands || [] }); else O.ready = null; return r; });
  return O.ready;
}
async function reload() { await load(true); if (CAT.after) CAT.after(); }
function formData(form) {
  const o = {};
  for (const el of form.elements) {
    if (!el.name) continue;
    if (el.type === "checkbox") { if (el.dataset.multi) (o[el.name] ||= []), el.checked && o[el.name].push(el.value); else o[el.name] = el.checked; }
    else o[el.name] = el.inputMode === "decimal" || el.inputMode === "numeric" ? String(el.value).replace(/[٠-٩]/g, (c) => "٠١٢٣٤٥٦٧٨٩".indexOf(c)).replace(/[۰-۹]/g, (c) => "۰۱۲۳۴۵۶۷۸۹".indexOf(c)).replace(/[٫]/g, ".").replace(/[,،\s]/g, "") : el.value;
  }
  return o;
}
// the module's own form window, laid out like the operations page's
function openDlg(title, body, foot, onSubmit) {
  let d = $("#odlg");
  if (!d) { d = document.createElement("dialog"); d.id = "odlg"; document.body.appendChild(d); }
  d.innerHTML = `<form method="dialog"><h3>${esc(title)}</h3><div class="body">${body}<p class="err full" role="alert"></p></div><div class="foot">${foot}<button class="btn quiet sp" value="close" type="button" data-close>${L(`إغلاق`, `Close`)}</button></div></form>`;
  const form = $("form", d);
  $("[data-close]", d).onclick = () => d.close();
  form.onsubmit = async (e) => {
    e.preventDefault();
    const btn = e.submitter;
    if (btn) btn.disabled = true;
    const r = await onSubmit(formData(form), btn?.value);
    if (btn) btn.disabled = false;
    if (r && r.ok === false) $(".err", d).textContent = r.error || L("تعذر الحفظ", "Unable to save");
    else if (r !== "stay") d.close();
  };
  if (!d.open) d.showModal();
  $(".body", d).scrollTop = 0;
  return d;
}
document.addEventListener("click", async (e) => {
  const b = e.target.closest("#odlg [data-rfile], #main [data-rfile]");
  if (!b) return;
  e.preventDefault();
  const w = window.open("", "_blank");
  const res = await api("report.file", { id: b.dataset.rfile });
  if (res.ok && res.url) { if (w) w.location = res.url; else location.href = res.url; }
  else { if (w) w.close(); alert(res.error || L("تعذر فتح الملف", "Unable to open the file")); }
});
function editBrand(b) {
  const isNew = !b;
  b = b || { id: "", name: "", active: true, sort: O.brands.length };
  const dlg = openDlg(isNew ? L("براند جديد", "New brand") : L("تعديل البراند", "Edit brand"), `
    <input type="hidden" name="id" value="${esc(b.id || "")}">
    <label class="full">${L(`اسم البراند`, `Brand name`)}<input name="name" required value="${esc(b.name)}"></label>
    <label>${L(`الترتيب`, `Display order`)}<input name="sort" inputmode="numeric" class="num" value="${esc(b.sort)}"></label>
    ${b.id === HOME ? `<input type="hidden" name="active" value="1">` : `<label class="check" style="align-self:end"><input type="checkbox" name="active" ${b.active ? "checked" : ""}>${L(`البراند يعمل`, `Brand is active`)}</label>`}
    ${isNew ? "" : `<label class="full">${L(`الشعار`, `Logo`)}${b.logo ? " ✓" : ""}<input type="file" name="logoFile" accept="image/png,image/jpeg"></label>`}`,
    `<button class="btn" value="save">${L(`حفظ`, `Save`)}</button>`, async (f) => {
      const { logoFile: _l, ...rest } = f;
      const file = $("[name=logoFile]", dlg)?.files?.[0];
      if (file) {
        if (file.size > 3 * 1024 * 1024) return { ok: false, error: L("حجم الشعار أكبر من 3 ميقا", "The logo is larger than 3 MB") };
        const data = await new Promise((ok) => { const fr = new FileReader(); fr.onload = () => ok(fr.result); fr.onerror = () => ok(""); fr.readAsDataURL(file); });
        const up = await api("brands.logo", { id: b.id, data });
        if (!up.ok) return up;
      }
      const r = await api("brands.save", { brand: { ...rest, active: rest.active !== false } });
      if (r.ok) { toast(L("تم الحفظ", "Saved")); await reload(); }
      return r;
    });
}
function editProduct(p, brand) {
  const isNew = !p;
  p = p || { brand_id: brand || HOME, section_id: O.sections[0]?.id, name_ar: "", price: "", pay_url: "", needs_visit: true, active: true, sort: 99 };
  openDlg(isNew ? L("منتج جديد", "New product") : L("تعديل المنتج", "Edit product"), `
    <input type="hidden" name="id" value="${esc(p.id || "")}">
    <label class="full">${L(`اسم المنتج`, `Product name (Arabic)`)}<input name="name_ar" required value="${esc(p.name_ar)}"></label>
    <label class="full">${L("الاسم بالإنجليزي", "English name")}<input name="name_en" dir="ltr" value="${esc(p.name_en || "")}"></label>
    ${O.brands.length > 1 ? `<label>${L(`البراند`, `Brand`)}<select name="brand_id">${O.brands.filter((b) => b.active || b.id === (p.brand_id || HOME)).map((b) => `<option value="${b.id}" ${b.id === (p.brand_id || HOME) ? "selected" : ""}>${esc(b.name)}</option>`).join("")}</select></label>` : ""}
    <label>${L(`القسم`, `Section`)}<select name="section_id">${O.sections.map((s) => `<option value="${s.id}" ${s.id === p.section_id ? "selected" : ""}>${esc(secName(s))}</option>`).join("")}</select></label>
    <label>${L(`السعر (ر.س)`, `Price (SAR)`)}<input name="price" required inputmode="decimal" class="num" value="${esc(p.price)}"></label>
    <label>${L(`الوحدة`, `Unit`)}<input name="unit" value="${esc(p.unit || "")}" placeholder="للزيارة"></label>
    <label>${L(`الترتيب`, `Display order`)}<input name="sort" inputmode="numeric" class="num" value="${esc(p.sort)}"></label>
    <label class="full">${L(`رابط الدفع في سلة`, `Salla payment link`)}<input name="pay_url" ${p.staff_only ? "" : "required"} class="num" value="${esc(p.pay_url)}" placeholder="https://salla.sa/homecarepro/..."></label>
    <label class="full">${L(`وصف قصير يظهر للعميل`, `Short description shown to customers`)}<textarea name="blurb">${esc(p.blurb || "")}</textarea></label>
    <p class="full" style="margin:0;font-weight:500">${L(`اسم المهمة عند الفريق`, `Task name shown to the team`)} <span style="font-weight:400;color:var(--muted)">${L(`(اتركه فاضي لياخذ اسم مهمة القسم)`, `(leave blank to use the section's task name)`)}</span></p>
    <label>${L(`بالعربي`, `Arabic`)}<input name="task_ar" value="${esc(p.task_ar || "")}"></label>
    <label>English<input name="task_en" dir="ltr" value="${esc(p.task_en || "")}"></label>
    <label>${L(`اردو`, `Urdu`)}<input name="task_ur" value="${esc(p.task_ur || "")}"></label>
    <label>${L(`يمنح اشتراكاً`, `Grants a subscription`)}<select name="grants_plan"><option value="">${L(`لا`, `No`)}</option>${Object.entries(PLAN).map(([k, t]) => `<option value="${k}" ${k === p.grants_plan ? "selected" : ""}>${t}</option>`).join("")}</select></label>
    <label>${L(`رقم المنتج في سلة`, `Salla product ID`)}<input name="salla_product_id" class="num" value="${esc(p.salla_product_id || "")}"></label>
    <label class="check"><input type="checkbox" name="price_from" ${p.price_from ? "checked" : ""}>${L(`السعر «يبدأ من»`, `Price shown as “from”`)}</label>
    <label class="check"><input type="checkbox" name="needs_visit" ${p.needs_visit ? "checked" : ""}>${L(`يحتاج موعد`, `Requires appointment`)}</label>
    <label class="check"><input type="checkbox" name="subscribers_only" ${p.subscribers_only ? "checked" : ""}>${L(`للمشتركين فقط`, `Subscribers only`)}</label>
    <label class="check"><input type="checkbox" name="active" ${p.active ? "checked" : ""}>${L(`ظاهر للعملاء`, `Visible to customers`)}</label>`,
    `<button class="btn" value="save">${L(`حفظ`, `Save`)}</button>`, async (f) => {
      const r = await api("products.save", { product: f });
      if (r.ok) { toast(L("تم الحفظ", "Saved")); await reload(); }
      return r;
    });
}

// ---------- customers (and who among them holds a running subscription) ----------
// the customers list: filters with their counts, a sort, and for each customer when they first reached us and when they last did
const CUST_F = [["all", "الكل", "All"], ["live", "مشترك ساري", "Active subscription"], ["low", "رصيده قارب يخلص", "Balance running low"], ["ending", "ينتهي خلال 30 يوم", "Ends within 30 days"], ["expired", "منتهي", "Expired"], ["buyers", "اشترى بدون اشتراك", "Bought, no subscription"], ["new", "جديد هالأسبوع", "New this week"], ["missing", "ناقص بيانات", "Missing details"]];
const CUST_SORT = [["last", "آخر تعامل", "Last contact"], ["new", "الأحدث انضماماً", "Newest first"], ["ending", "ينتهي قريباً", "Ending soonest"], ["balance", "الرصيد الأقل", "Lowest balance"], ["code", "الرقم", "Code"]];
const CUST_SRC = { salla: ["سلة", "Salla"], manual: ["يدوي", "Manual"], app: ["يدوي", "Manual"] };
function agoText(d, t) {
  if (!d) return "";
  const n = Math.round((Date.parse(t) - Date.parse(d)) / 86400000);
  if (n <= 0) return L("اليوم", "Today");
  if (n === 1) return L("أمس", "Yesterday");
  if (n < 30) return L(`قبل <span class="num">${n}</span> يوم`, `<span class="num">${n}</span> days ago`);
  return `<span class="num">${esc(d)}</span>`;
}
async function viewSubs() {
  const v = $("#main");
  v.classList.add("ops");
  if (O.custFilter === "subs") O.custFilter = "live";
  if (!CUST_F.some(([k]) => k === O.custFilter)) O.custFilter = "all";
  if (!CUST_SORT.some(([k]) => k === O.custSort)) O.custSort = "last";
  v.innerHTML = `<div class="bar"><h2>${L(`العملاء`, `Customers`)}</h2><button class="btn ghost" id="tpl">${L(`قالب Excel للمشتركين`, `Subscriber Excel template`)}</button><label class="btn ghost" style="cursor:pointer">${L(`استيراد مشتركين`, `Import subscribers`)}<input id="file" type="file" accept=".xlsx,.xls,.csv" hidden></label><button class="btn" id="add">${L(`عميل جديد`, `New customer`)}</button></div>
    <div class="chips cchips" id="cchips"></div>
    <div class="cfind"><label><input id="cq" type="search" placeholder="${L(`ابحث بالاسم أو الرقم أو الجوال أو الحي أو العنوان`, `Search by name, code, mobile, district or address`)}" value="${esc(O.custQ || "")}"></label><label><select id="csort" aria-label="${L(`الترتيب`, `Sort`)}">${CUST_SORT.map(([k, ar, en]) => `<option value="${k}" ${k === O.custSort ? "selected" : ""}>${L(ar, en)}</option>`).join("")}</select></label></div>
    <div id="list"><div class="empty">${L(`جاري التحميل…`, `Loading…`)}</div></div>`;
  let total = 0, counts = {}, seq = 0, timer = 0;
  const chips = () => {
    $("#cchips").innerHTML = CUST_F.map(([k, ar, en]) => `<button class="chip" data-cf="${k}" aria-pressed="${O.custFilter === k}">${L(ar, en)}${counts[k] != null ? ` <span class="num cn">${counts[k]}</span>` : ""}</button>`).join("");
  };
  chips();
  // one page from the server: search, filter and sort run in the database, 50 customers at a time
  async function load(more) {
    const my = ++seq;
    const r = await api("customers.page", { q: (O.custQ || "").trim(), filter: O.custFilter, sort: O.custSort, offset: more ? O.customers.length : 0, limit: 50 });
    if (my !== seq || !CAT.on("clist") || !$("#list")) return;
    if (!r.ok) return ($("#list").innerHTML = `<div class="empty">${esc(r.error)}</div>`);
    O.customers = more ? [...O.customers, ...r.customers] : r.customers;
    total = r.total; counts = r.counts || {};
    chips(); draw();
  }
  v.onclick = (e) => {
    const f = e.target.closest("[data-cf]");
    if (f) { O.custFilter = f.dataset.cf; chips(); $("#list").innerHTML = `<div class="empty">${L(`جاري التحميل…`, `Loading…`)}</div>`; return load(false); }
    const b = e.target.closest("[data-cust]");
    if (b) editSub(O.customers.find((c) => c.phone === b.dataset.cust));
    if (e.target.id === "more") { e.target.disabled = true; e.target.textContent = L("جاري التحميل…", "Loading…"); load(true); }
    if (e.target.id === "add") editSub(null);
    if (e.target.id === "tpl") template();
  };
  $("#file").onchange = (e) => importFile(e.target.files[0]);
  $("#csort").onchange = (e) => { O.custSort = e.target.value; load(false); };
  O.customers = [];
  const t = today();
  const draw = () => {
    const q = (O.custQ || "").trim(), rows = O.customers;
    if (!rows.length) return ($("#list").innerHTML = `<div class="list"><div class="empty"><b>${O.custFilter === "all" ? L("لا يوجد عملاء", "No customers") : L("لا يوجد عملاء هنا", "No customers here")}</b>${q ? L("غيّر كلمة البحث.", "Try a different search.") : ""}</div></div>`);
    $("#list").innerHTML = `<div class="hint" style="margin-bottom:6px">${L(`<span class="num">${total}</span> عميل`, `<span class="num">${total}</span> ${Number(total) === 1 ? "customer" : "customers"}`)}${rows.length < total ? L(` · المعروض <span class="num">${rows.length}</span>`, ` · showing <span class="num">${rows.length}</span>`) : ""}</div><div class="list scroll"><table class="ctab"><thead><tr><th>${L(`الرقم`, `Code`)}</th><th>${L(`العميل`, `Customer`)}</th><th>${L(`الاشتراك`, `Subscription`)}</th><th>${L(`الرصيد`, `Balance`)}</th><th>${L(`ينتهي`, `Expires`)}</th><th>${L(`آخر تعامل`, `Last contact`)}</th><th>${L(`عميل منذ`, `Customer since`)}</th><th></th></tr></thead><tbody>${rows.map((c) => {
      const s = c.sub, left = s ? s.visits_total - s.visits_used : 0, src = CUST_SRC[c.source];
      const tags = `${s?.live ? `<span class="ctag live" title="${L("مشترك ساري", "Active subscription")}">●</span>` : ""}${c.missing ? `<span class="ctag" title="${L("ناقص العنوان أو الاسم", "Address or name missing")}">⚠️</span>` : ""}`;
      return `<tr><td class="num">${esc(c.code || "")}</td><td><div class="cname">${esc(c.name)}${tags}</div><div class="hint"><span class="num">${esc(localPhone(c.phone))}</span>${c.district ? ` · ${esc(c.district)}` : ""} · ${src ? L(src[0], src[1]) : L("واتساب", "WhatsApp")}</div></td>
        <td>${s?.live ? `<span class="pill">${PLAN[s.plan]}</span>` : s ? `<span class="pill ${s.ends_on < t ? "bad" : "off"}">${s.ends_on < t ? L("منتهي", "Expired") : L("موقوف", "Inactive")}</span>` : `<span class="hint">${L(`غير مشترك`, `Not subscribed`)}</span>`}</td>
        <td>${s?.live ? `<span class="num">${left}</span> ${L(`من`, `of`)} <span class="num">${s.visits_total}</span><div class="meter ${left <= 2 ? "low" : ""}"><i style="width:${s.visits_total ? Math.round((left / s.visits_total) * 100) : 0}%"></i></div>` : ""}</td>
        <td>${s ? `<span class="num">${esc(s.ends_on)}</span>` : ""}</td>
        <td class="num">${agoText(c.last_on, t)}</td>
        <td class="num">${c.since ? esc(c.since) : ""}</td>
        <td><button class="btn quiet" data-cust="${esc(c.phone)}">${L(`فتح`, `Open`)}</button></td></tr>`;
    }).join("")}</tbody></table></div>${rows.length < total ? `<div style="text-align:center;margin-top:10px"><button class="btn ghost" id="more">${L(`المزيد (باقي <span class="num">${total - rows.length}</span>)`, `Load more (<span class="num">${total - rows.length}</span> remaining)`)}</button></div>` : ""}`;
  };
  // the search waits for a short pause in typing, then asks the server
  $("#cq").oninput = (e) => { O.custQ = e.target.value; clearTimeout(timer); timer = setTimeout(() => load(false), 300); };
  load(false);
}
function editSub(c) {
  const isNew = !c;
  c = c || { phone: "", name: "", district: "", national_address: "", map_url: "", sub: null };
  const d = openDlg(isNew ? L("عميل جديد", "New customer") : `${c.code ? c.code + " · " : ""}${c.name || L("عميل", "Customer")}`, `
    <label>${L(`جوال العميل`, `Customer mobile`)}<input name="phone" required inputmode="tel" class="num" value="${esc(localPhone(c.phone))}" placeholder="05XXXXXXXX" ${isNew ? "" : "readonly"}></label>
    <label>${L(`اسم العميل`, `Customer name`)}<input name="name" value="${esc(c.name === "عميل" ? "" : c.name || "")}"></label>
    <label>${L(`الحي`, `District`)}<input name="district" value="${esc(c.district || "")}"></label>
    <label>${L(`العنوان الوطني المختصر`, `Short National Address`)}<input name="national_address" class="num" value="${esc(c.national_address || "")}"></label>
    <label class="full">${L(`رابط الموقع`, `Location link`)}<input name="map_url" class="num" value="${esc(c.map_url || "")}"></label>
    <label class="full">${L(`رقم إضافي للعميل (يحجز من نفس الاشتراك)`, `Additional number (books from the same subscription)`)}<input name="alt_phone" inputmode="tel" class="num" value="${esc(c.alt_phone ? localPhone(c.alt_phone) : "")}" placeholder="05XXXXXXXX" ${isNew ? "" : "data-wait"}></label>
    ${isNew ? "" : `<label class="check full"><input type="checkbox" name="report_auto" data-wait ${c.report_auto === false ? "" : "checked"}>${L(`تقرير الزيارة يوصله تلقائياً`, `Visit report goes out automatically`)}</label>`}
    <div class="full" id="hist">${isNew ? `<p class="hint">${L(`احفظ العميل أولاً، ثم افتحه لإضافة اشتراك أو منتج لسجله.`, `Save the customer first, then reopen the record to add a subscription or a product.`)}</p>` : `<p class="hint">${L(`جاري تحميل السجل…`, `Loading record…`)}</p>`}</div>`,
    `<button class="btn" value="save">${L(`حفظ بيانات العميل`, `Save customer details`)}</button>`, async (f) => {
      // the extra number is sent only once the record has shown what is saved, so an early save never clears it
      const alt = $("[name=alt_phone]", d).hasAttribute("data-wait") ? {} : { alt_phone: f.alt_phone };
      const ra = $("[name=report_auto]", d);
      if (ra && !ra.hasAttribute("data-wait")) alt.report_auto = ra.checked;
      const r = await api("customers.save", { customer: { phone: f.phone, name: f.name, district: f.district, national_address: f.national_address, map_url: f.map_url, ...alt, subscribed: false, sub: {} } });
      if (r.ok) { toast(L("تم الحفظ", "Saved")); viewSubs(); }
      return r;
    });
  if (!isNew) custHistory(c, d);
}
// the customer's record: every subscription and every order or product, newest first, with a way to add either
async function custHistory(c, d) {
  // the customer, their subscriptions, their orders and the last page of the chat come in one request
  const r = await api("customers.record", { phone: c.phone });
  const box = $("#hist", d);
  if (!box) return;
  if (!r.ok) return (box.innerHTML = `<p class="hint">${esc(r.error || L("تعذر تحميل السجل", "Unable to load the record"))}</p>`);
  const t = today(), full = r.customer || c;
  // the customer's second number, as saved: shown in the form, which may now send it back
  const altIn = $("[name=alt_phone]", d);
  if (altIn && altIn.hasAttribute("data-wait")) { if (!altIn.value) altIn.value = full.alt_phone ? localPhone(full.alt_phone) : ""; altIn.removeAttribute("data-wait"); }
  const raIn = $("[name=report_auto]", d);
  if (raIn && raIn.hasAttribute("data-wait")) { raIn.checked = full.report_auto !== false; raIn.removeAttribute("data-wait"); }
  const subs = (r.subs || []).slice().sort((x, y) => (x.starts_on < y.starts_on ? 1 : -1));
  const orders = (r.visits || []).slice().sort((x, y) => ((x.date || x.created) < (y.date || y.created) ? 1 : -1));
  const state = (x) => (!x.active ? L("موقوف", "Inactive") : x.ends_on < t ? L("منتهي", "Expired") : L("ساري", "Active"));
  box.innerHTML = `
    <div class="bar" style="margin-top:6px"><h4 style="margin:0;margin-inline-end:auto">${L(`الاشتراكات`, `Subscriptions`)}</h4><button type="button" class="btn quiet" id="addSub">${L(`＋ إضافة اشتراك`, `＋ Add subscription`)}</button></div>
    ${subs.length ? `<div class="list scroll"><table><thead><tr><th>${L(`النوع`, `Type`)}</th><th>${L(`الفترة`, `Period`)}</th><th>${L(`الرصيد`, `Balance`)}</th><th>${L(`الحالة`, `Status`)}</th><th></th></tr></thead><tbody>${subs.map((x, i) => `<tr><td>${esc(PLAN[x.plan] || x.plan)}${x.purchase?.no ? ` <span class="hint num">#${x.purchase.no}</span>` : ""}${x.national_address ? `<br><span class="hint num">🏠 ${esc(x.national_address)}</span>` : ""}</td><td class="num">${esc(x.starts_on)} ${ARROW} ${esc(x.ends_on)}</td><td class="num">${x.visits_total - x.visits_used} ${L(`من`, `of`)} ${x.visits_total}</td><td>${state(x)}</td><td><button type="button" class="btn quiet" data-sub="${i}">${L(`تعديل`, `Edit`)}</button></td></tr>`).join("")}</tbody></table></div>` : `<p class="hint">${L(`لا يوجد اشتراك مسجل.`, `No subscriptions on record.`)}</p>`}
    <div class="bar" style="margin-top:14px"><h4 style="margin:0;margin-inline-end:auto">${L(`المنتجات والطلبات`, `Products and orders`)}</h4><button type="button" class="btn quiet" id="addProd">${L(`＋ إضافة منتج`, `＋ Add product`)}</button></div>
    ${orders.length ? `<div class="list scroll"><table><thead><tr><th>${L(`الطلب`, `Order`)}</th><th>${L(`المنتج أو الخدمة`, `Product or service`)}</th><th>${L(`التاريخ`, `Date`)}</th><th>${L(`الحالة`, `Status`)}</th><th>${L(`المبلغ`, `Amount`)}</th></tr></thead><tbody>${orders.map((v) => `<tr><td class="num">#${v.no}</td><td>${esc(svcQ(v))}</td><td class="num">${esc(v.date || String(v.created || "").slice(0, 10))}</td><td>${esc(stLabel(v))}</td><td class="num">${v.subscriptionId ? L("من الاشتراك", "From subscription") : `${v.price} ${L(`ر.س`, `SAR`)}${v.paid ? L(" · مدفوع", " · paid") : L(" · غير مدفوع", " · unpaid")}`}</td></tr>`).join("")}</tbody></table></div>` : `<p class="hint">${L(`لا توجد طلبات مسجلة.`, `No orders on record.`)}</p>`}`;
  if ((r.reports || []).length) box.insertAdjacentHTML("beforeend", `<div class="bar" style="margin-top:14px"><h4 style="margin:0;margin-inline-end:auto">${L(`التقارير (`, `Reports (`)}${r.reports.length})</h4></div>${repTable(r.reports, false)}`);
  if (full.note) box.insertAdjacentHTML("afterbegin", `<p class="hint" style="margin:6px 0 0"><b>${L(`ملاحظة:`, `Note:`)}</b> ${esc(full.note)}</p>`);
  // what the customer has paid in all (Salla up to 18/12/2026, then every paid order here), kept on the customer row
  if (full.spend_orders != null) box.insertAdjacentHTML("afterbegin", `<div class="spend"><span>${L(`الطلبات`, `Orders`)} <b class="num">${full.spend_orders}</b></span><span>${L(`المدفوع`, `Paid`)} <b class="num">${Number(full.spend_total || 0).toLocaleString("en-US")}</b> ${L(`ر.س`, `SAR`)}</span>${full.spend_last ? `<span class="hint">${L(`آخر دفع`, `Last paid`)} <bdi class="num">${esc(full.spend_last)}</bdi></span>` : ""}</div>`);
  const old = (Array.isArray(full.purchases) ? full.purchases : []).slice().reverse();
  if (old.length) box.insertAdjacentHTML("beforeend", `<div class="bar" style="margin-top:14px"><h4 style="margin:0;margin-inline-end:auto">${L(`مشتريات سلة السابقة (`, `Previous Salla purchases (`)}${old.length})</h4>${full.salla_visits ? `<span class="hint">${L(`الزيارات المنفذة:`, `Visits carried out:`)} ${full.salla_visits}</span>` : ""}</div>
    <div class="list scroll" style="max-height:260px;overflow:auto"><table><thead><tr><th>${L(`التاريخ`, `Date`)}</th><th>${L(`المنتج`, `Product`)}</th><th>${L(`الكمية`, `Quantity`)}</th><th>${L(`رقم الطلب`, `Order number`)}</th><th>${L(`الحالة`, `Status`)}</th></tr></thead><tbody>${old.map((x) => `<tr><td class="num">${esc(x.d)}</td><td>${esc(x.n)}</td><td class="num">${esc(x.q)}</td><td class="num">${esc(x.o)}</td><td>${esc(x.s)}</td></tr>`).join("")}</tbody></table></div>`);
  box.insertAdjacentHTML("beforeend", `<div class="bar" style="margin-top:14px"><h4 style="margin:0;margin-inline-end:auto">${L(`المحادثة`, `Conversation`)}</h4><span class="hint">${L(`واتساب دارك وبستانين · للإدارة فقط`, `Darak and Bostanen WhatsApp · management only`)}</span></div><div id="chat"><p class="hint">${L(`جاري تحميل المحادثة…`, `Loading conversation…`)}</p></div>`);
  custChat(c, box, r.chat);
  $("#addSub", box).onclick = () => subForm(c, null);
  $("#addProd", box).onclick = () => prodForm(c);
  box.querySelectorAll("[data-sub]").forEach((el) => (el.onclick = () => subForm(c, subs[Number(el.dataset.sub)])));
}
// the WhatsApp chat with the customer on Darak's number and Bostanen's number: what they wrote, the bot's replies and the office's own replies from the app,
// oldest at the top, the last 100 first with a button for older ones
async function custChat(c, box, firstPage) {
  const el = $("#chat", box);
  if (!el) return;
  const all = [];
  const bst = (m) => m.line === "bostanen";
  const who = (m) => m.direction === "in" || (m.direction === "history" && m.status === "in") ? ["in", bst(m) ? L("العميل · بستانين", "Customer · Bostanen") : L("العميل", "Customer")]
    : m.direction === "out" && bst(m) && /^\[المكتب\]/.test(m.body || "") ? ["us", L("مكتب بستانين", "Bostanen office")]
    : m.direction === "out" ? ["bot", bst(m) ? L("بوت بستانين", "Bostanen bot") : L("البوت", "Bot")]
    : m.direction === "echo" ? ["us", m.kind === "interactive" || m.kind === "button" ? L("دارك (زر من التطبيق)", "Darak (button from the app)") : L("ردّنا من التطبيق", "Our reply from the app")]
    : ["us", L("دارك (قبل النظام)", "Darak (before the system)")];
  const local = (iso) => new Date(Date.parse(iso) + 3 * 3600000).toISOString();
  const draw = (more, keep) => {
    const list = $(".chat", el), before = list ? list.scrollHeight - list.scrollTop : 0;
    let day = "";
    el.innerHTML = `${more ? `<button type="button" class="btn quiet" id="older" style="margin-bottom:8px">${L(`الأقدم`, `Older`)}</button>` : ""}<div class="chat">${all.map((m) => {
      const t = local(m.created_at), d = t.slice(0, 10), [k, name] = who(m), bad = m.status === "failed";
      const sep = d !== day ? `<div class="sep">${esc(dayLabel(d))}${d.slice(0, 4) !== today().slice(0, 4) ? " " + d.slice(0, 4) : ""}</div>` : "";
      day = d;
      return `${sep}<div class="msg ${k}${bad ? " failed" : ""}"><small>${name} · <span class="num">${esc(time12(t.slice(11, 16)))}</span>${bad ? L(" · لم تُرسل", " · not sent") : ""}</small>${esc(m.body || "")}</div>`;
    }).join("")}</div>`;
    const now = $(".chat", el);
    now.scrollTop = keep ? now.scrollHeight - before : now.scrollHeight;
    const btn = $("#older", el);
    if (btn) btn.onclick = () => { btn.disabled = true; load(true); };
  };
  async function load(older) {
    const first = all[0];
    // the newest page arrived with the record; only older pages are asked for
    // read here with both numbers' messages (the record's own first page holds Darak's number only)
    const r = await api("customers.chat", { phone: c.phone, ...(older && first ? { beforeAt: first.created_at, beforeId: first.id } : {}) });
    if (!$("#chat", box)) return;
    if (!r.ok) return (el.innerHTML = `<p class="hint">${esc(r.error || L("تعذر تحميل المحادثة", "Unable to load the conversation"))}</p>`);
    all.unshift(...(r.messages || []).slice().reverse());
    if (!all.length) return (el.innerHTML = `<p class="hint">${L(`لا توجد رسائل واتساب مع هذا العميل.`, `There are no WhatsApp messages with this customer.`)}</p>`);
    draw(!!r.more, older);
  }
  load(false);
}
// one subscription of a customer: add a new one, edit, stop, or delete one added by mistake
function subForm(c, x) {
  const t = today(), back = () => { viewSubs(); editSub(c); };
  const s = x || { plan: "garden", starts_on: t, ends_on: (Number(t.slice(0, 4)) + 1) + t.slice(4), visits_total: 12, visits_used: 0, active: true };
  const d = openDlg(`${x ? L("تعديل اشتراك", "Edit subscription") : L("إضافة اشتراك", "Add subscription")} · ${c.name || L("عميل", "Customer")}`, `
    <input type="hidden" name="id" value="${esc(s.id || "")}">
    <label>${L(`نوع الاشتراك`, `Subscription type`)}<select name="plan">${Object.entries(PLAN).map(([k, n]) => `<option value="${k}" ${k === s.plan ? "selected" : ""}>${n}</option>`).join("")}</select></label>
    <label>${L(`رقم الطلب في سلة`, `Salla order number`)}<input name="order_no" class="num" value="${esc(s.order_no || "")}"></label>
    <label>${L(`تاريخ البداية`, `Start date`)}<input name="starts_on" type="date" required value="${esc(s.starts_on)}"></label>
    <label>${L(`تاريخ النهاية`, `End date`)}<input name="ends_on" type="date" required value="${esc(s.ends_on)}"></label>
    <label>${L(`عدد الزيارات`, `Number of visits`)}<input name="visits_total" inputmode="numeric" class="num" value="${esc(s.visits_total)}"></label>
    <label>${L(`المستخدم منها`, `Visits used`)}<input name="visits_used" inputmode="numeric" class="num" value="${esc(s.visits_used)}"></label>
    <label class="full">${L(`تاريخ آخر زيارة`, `Date of last visit`)}<input name="last_visit_on" type="date" value="${esc(s.last_visit_on || "")}"><span class="hint">${L(`اتركه فارغاً إذا لم يزر بعد.`, `Leave blank if there has been no visit yet.`)}</span></label>
    <label class="full">${L(`العنوان الوطني للمنزل`, `National Address of the home`)}<input name="national_address" class="num" placeholder="RUHA1234" value="${esc(s.national_address || "")}"><span class="hint">${L(`إذا انكتب، الاشتراك يتبع المنزل: أي رقم عنوانه الوطني نفس هذا يحجز منه. إذا انتقل العميل غيّره هنا، أو غيّر عنوانه في ملفه وينتقل الاشتراك معه. فارغ = الاشتراك على الرقم فقط.`, `If entered, the subscription follows the home: any number registered at this National Address can book from it. If the customer moves, change it here, or change the address on their record and the subscription moves with it. Left blank, the subscription is tied to the number only.`)}</span></label>
    <label class="check full"><input type="checkbox" name="no_rebook" ${s.no_rebook ? "checked" : ""}>${L(`لا ترسل له تذكير الحجز`, `Do not send booking reminders`)}</label>
    <label class="check full"><input type="checkbox" name="active" ${s.active !== false ? "checked" : ""}>${L(`اشتراك ساري (ينحسب له رصيد زيارات ويحجز منه في الواتساب)`, `Active subscription (holds a visit balance that can be booked on WhatsApp)`)}</label>`,
    `<button class="btn" value="save">${L(`حفظ`, `Save`)}</button>${x ? `<button class="btn danger" value="remove">${L(`حذف الاشتراك`, `Delete subscription`)}</button>` : ""}<button class="btn quiet" value="back">${L(`رجوع للعميل`, `Back to customer`)}</button>`, async (f, which) => {
      if (which === "back") { setTimeout(back); return; }
      if (which === "remove") {
        if (!confirm(L("حذف هذا الاشتراك نهائياً؟ العميل نفسه يبقى.", "Delete this subscription permanently? The customer record will remain."))) return "stay";
        const r = await api("subs.remove", { id: f.id });
        if (r.ok) { toast(L("تم حذف الاشتراك", "Subscription deleted")); setTimeout(back); }
        return r;
      }
      const r = await api("subs.save", { sub: { id: f.id, phone: c.phone, plan: f.plan, order_no: f.order_no, starts_on: f.starts_on, ends_on: f.ends_on, visits_total: f.visits_total, visits_used: f.visits_used, last_visit_on: f.last_visit_on, national_address: f.national_address, no_rebook: !!f.no_rebook, active: !!f.active } });
      if (r.ok) { toast(L("تم حفظ الاشتراك", "Subscription saved")); setTimeout(back); }
      return r;
    });
  const f = $("form", d);
  if (!x) f.plan.onchange = () => (f.visits_total.value = f.plan.value === "garden" ? 12 : 4);
}
// ---------- the report record: every send of a visit report, with the PDF exactly as it went out ----------
const REP_WHY = () => ({ no_window: L("العميل خارج نافذة 24 ساعة", "Outside the 24-hour window"), template_failed: L("القالب ما انرسل", "Template not sent"), send_failed: L("تعذر الإرسال", "Not sent"), other_brand: L("براند آخر", "Another brand"), no_photos: L("بدون صور", "No photos"), no_phone: L("بدون جوال", "No mobile"), no_key: L("مفتاح واتساب", "WhatsApp key"), delivery_failed: L("واتساب رفض الملف", "WhatsApp refused the file") });
const repWhen = (iso) => { const t = new Date(Date.parse(iso) + 3 * 3600000).toISOString(); return `${t.slice(0, 10)} ${time12(t.slice(11, 16))}`; };
function repTable(list, who = true) {
  if (!list || !list.length) return `<p class="hint">${L(`ما فيه تقارير مرسلة`, `No reports sent`)}</p>`;
  return `<div class="scroll"><table><thead><tr><th>${L(`الوقت`, `Time`)}</th><th>${L(`الطلب`, `Order`)}</th>${who ? `<th>${L(`العميل`, `Customer`)}</th>` : ""}<th>${L(`الإرسال`, `Sending`)}</th><th>${L(`النتيجة`, `Result`)}</th><th></th></tr></thead><tbody>${list.map((x) => `<tr>
    <td class="num">${esc(repWhen(x.at))}</td><td class="num">#${esc(x.no ?? "")}</td>${who ? `<td>${esc(x.customer || "—")}</td>` : ""}
    <td>${x.mode === "auto" ? L("تلقائي", "Automatic") : L("يدوي", "Manual")}${x.channel === "template" ? ` · ${L("قالب", "Template")}` : ""}</td>
    <td>${x.status === "sent" ? `<span class="pill">${L("أُرسل", "Sent")}</span>` : `<span class="pill off">${esc(REP_WHY()[x.reason] || L("ما انرسل", "Not sent"))}</span>`}</td>
    <td>${x.status === "sent" ? `<button type="button" class="btn quiet" data-rfile="${esc(x.id)}">${L(`تنزيل`, `Download`)}</button>` : ""}</td></tr>`).join("")}</tbody></table></div>`;
}
// any download button of the record, wherever it is shown (today, order, customer, service log)
document.addEventListener("click", async (e) => {
  const b = e.target.closest("[data-rfile]");
  if (!b) return;
  e.preventDefault();
  const w = window.open("", "_blank");
  const res = await api("report.file", { id: b.dataset.rfile });
  if (res.ok && res.url) { if (w) w.location = res.url; else location.href = res.url; }
  else { if (w) w.close(); alert(res.error || L("تعذر فتح الملف", "Unable to open the file")); }
});
// a product or service the customer bought, recorded on their history: already carried out, or still waiting for a visit time
function prodForm(c) {
  const list = O.products.filter((p) => p.active), back = () => { viewSubs(); editSub(c); };
  const d = openDlg(`${L(`إضافة منتج ·`, `Add product ·`)} ${c.name || L("عميل", "Customer")}`, `
    <label class="full">${L(`المنتج`, `Product`)}<select name="pid">${list.map((p) => `<option value="${p.id}">${esc(secName(O.sections.find((x) => x.id === p.section_id)) + " · " + prodName(p))}</option>`).join("")}</select></label>
    <label>${L(`العدد`, `Quantity`)}<input name="qty" type="number" min="1" max="99" inputmode="numeric" class="num" value="1"></label>
    <label>${L(`تاريخ الشراء أو التنفيذ`, `Date of purchase or service`)}<input name="date" type="date" required value="${today()}"></label>
    <label>${L(`المبلغ (ر.س)`, `Amount (SAR)`)}<input name="price" inputmode="decimal" class="num" value="${esc(list[0]?.price ?? "")}"></label>
    <label>${L(`الحالة`, `Status`)}<select name="status"><option value="done">${L(`تم التنفيذ أو التسليم`, `Carried out or delivered`)}</option><option value="new">${L(`يحتاج تحديد موعد`, `Needs an appointment`)}</option></select></label>
    <label>${L(`رقم الطلب في سلة`, `Salla order number`)}<input name="order_no" class="num"></label>
    <label class="check full"><input type="checkbox" name="paid" checked>${L(`مدفوع`, `Paid`)}</label>
    <label class="full">${L(`ملاحظات`, `Notes`)}<textarea name="notes"></textarea></label>`,
    `<button class="btn" value="save">${L(`حفظ`, `Save`)}</button><button class="btn quiet" value="back">${L(`رجوع للعميل`, `Back to customer`)}</button>`, async (f, which) => {
      if (which === "back") { setTimeout(back); return; }
      const p = list.find((x) => x.id === f.pid);
      if (!p) return { ok: false, error: L("اختر المنتج", "Please select a product") };
      const r = await api("visits.save", { visit: { customer: c.name || "عميل", phone: c.phone, district: c.district, nationalAddress: c.national_address, map: c.map_url, sectionId: p.section_id, productId: p.id, service: p.name_ar, qty: f.qty,
        date: f.status === "done" ? f.date : "", price: f.price, paid: !!f.paid, status: p.grants_plan ? "awaiting_payment" : f.status, orderNo: f.order_no, notes: f.status === "done" ? f.notes : [f.notes, `تاريخ الشراء ${f.date}`].filter(Boolean).join(" · ") } });
      if (r.ok) { if (r.warn) alert(r.warn); else toast(L("تمت الإضافة لسجل العميل", "Added to the customer's record")); setTimeout(back); }
      return r;
    });
  const f = $("form", d), sync = () => { const p = list.find((x) => x.id === f.pid.value); f.price.value = p ? Math.round(Number(p.price) * Math.max(1, Math.round(Number(f.qty.value)) || 1) * 100) / 100 : ""; f.status.closest("label").hidden = !!p?.grants_plan; };
  f.pid.onchange = sync; f.qty.oninput = sync; sync();
}
const HEAD = { name: ["الاسم", "اسم العميل", "name"], phone: ["الجوال", "رقم الجوال", "الرقم", "phone", "mobile"], plan: ["نوع الاشتراك", "الاشتراك", "الباقة", "plan"], starts_on: ["تاريخ البداية", "تاريخ الاشتراك", "البداية", "start", "start date"], ends_on: ["تاريخ النهاية", "النهاية", "end", "end date"], visits_total: ["عدد الزيارات", "الإجمالي", "total", "total visits"], visits_used: ["الزيارات المستخدمة", "المستخدم", "used", "visits used"], order_no: ["رقم الطلب", "order", "order number"], last_visit_on: ["آخر زيارة", "تاريخ آخر زيارة", "اخر زيارة", "last visit"] };
async function template() {
  if (!(await xlsx())) return toast(L("تعذر تحميل أداة Excel، حاول مرة ثانية", "The Excel tool did not load. Please try again."));
  const ws = XLSX.utils.aoa_to_sheet(L([["الاسم", "الجوال", "نوع الاشتراك", "تاريخ البداية", "تاريخ النهاية", "عدد الزيارات", "الزيارات المستخدمة", "رقم الطلب", "آخر زيارة"], ["مثال: محمد", "0500000000", "حديقة", "2026-09-01", "2027-09-01", 12, 3, "", "2026-11-20"]],
    [["Name", "Mobile", "Plan", "Start date", "End date", "Total visits", "Visits used", "Order number", "Last visit"], ["Example: Mohammed", "0500000000", "Garden", "2026-09-01", "2027-09-01", 12, 3, "", "2026-11-20"]]));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, L("المشتركون", "Subscribers"));
  XLSX.writeFile(wb, "darak-subscribers-template.xlsx");
}
function isoDate(v) {
  if (v == null || v === "") return "";
  if (v instanceof Date) return new Date(v.getTime() - v.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  const s = String(v).trim().replace(/[٠-٩]/g, (c) => "٠١٢٣٤٥٦٧٨٩".indexOf(c));
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  return m ? `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}` : "";
}
const planOf = (v) => (/آفات|افات|مكافحة|pest/i.test(String(v)) ? "pest" : /حديق|بستن|عناية|garden/i.test(String(v)) ? "garden" : "");
async function importFile(file) {
  if (!file) return;
  if (!(await xlsx())) return toast(L("تعذر تحميل أداة Excel، حاول مرة ثانية", "The Excel tool did not load. Please try again."));
  const wb = XLSX.read(await file.arrayBuffer(), { cellDates: true });
  const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
  const pick = (row, key) => { for (const [h, v] of Object.entries(row)) if (HEAD[key].some((n) => String(h).trim().toLowerCase() === n.toLowerCase())) return v; return ""; };
  const rows = raw.map((r) => ({ name: String(pick(r, "name")).trim(), phone: String(pick(r, "phone")).trim(), plan: planOf(pick(r, "plan")), starts_on: isoDate(pick(r, "starts_on")), ends_on: isoDate(pick(r, "ends_on")), visits_total: pick(r, "visits_total"), visits_used: pick(r, "visits_used"), order_no: String(pick(r, "order_no")).trim(), last_visit_on: isoDate(pick(r, "last_visit_on")) }))
    .filter((r) => r.phone && !/^(مثال|example)/i.test(r.name));
  $("#file").value = "";
  if (!rows.length) return toast(L("لم أجد صفوفاً فيها رقم جوال. تأكد من عناوين الأعمدة مثل القالب.", "No rows with a mobile number were found. Please check that the column headings match the template."));
  if (!confirm(L(`سيتم استيراد ${rows.length} مشترك. المتابعة؟`, `${pl(rows.length, "subscriber", "subscribers")} will be imported. Do you wish to continue?`))) return;
  const r = await api("subs.import", { rows });
  if (!r.ok) return toast(r.error);
  alert(`${L(`تمت الإضافة:`, `Added:`)} ${r.added}${L(`\nتم التحديث:`, `\nUpdated:`)} ${r.updated}${r.skipped.length ? `${L(`\nلم تُستورد (بيانات ناقصة):`, `\nNot imported (incomplete data):`)} ${r.skipped.map((x) => L(x, String(x).replace("سطر", "Row"))).join(L("، ", ", "))}` : ""}`);
  viewSubs();
}

// the customers screen, and a customer opened by mobile (a link from the operations page)
async function customers() { await load(); return viewSubs(); }
async function openCustomer(phone) {
  await load();
  const r = await api("customers.page", { q: localPhone(phone), filter: "all", sort: "", offset: 0, limit: 5 });
  const cu = (r.customers || []).find((x) => x.phone === phone);
  if (cu) editSub(cu); else toast(L("ما لقينا ملف العميل", "Customer record not found"));
}
const CAT = window.CAT = { on: () => false, after: null, load, customers, openCustomer, products: () => O.products, brands: () => O.brands, sections: () => O.sections,
  editProduct: async (id, brand) => { await load(); editProduct(id ? O.products.find((p) => p.id === id) : null, brand); },
  editBrand: async (id) => { await load(); editBrand(id ? O.brands.find((x) => x.id === id) : null); } };
})();
