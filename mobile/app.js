
const api = {
  get: async (url) => {
    const res = await fetch(url);
    if (!res.ok) throw new Error(await safeError(res));
    return res.json();
  },
  send: async (url, method, body) => {
    const res = await fetch(url, {
      method,
      headers: {"Content-Type": "application/json"},
      body: body ? JSON.stringify(body) : undefined
    });
    if (!res.ok) throw new Error(await safeError(res));
    return res.json();
  }
};

let currentEditId = null;
let currentResumedReportId = null;

function $(id){ return document.getElementById(id); }
function escapeHtml(v){ return String(v ?? "").replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m])); }

async function safeError(res){
  try {
    const data = await res.json();
    return data.detail || data.message || res.statusText;
  } catch {
    return res.statusText;
  }
}

function showMessage(message){
  window.alert(message);
}

function setStatus(ok, text){
  const el = $("serverStatus");
  el.textContent = text;
  el.style.background = ok ? "#dcfce7" : "#fee2e2";
  el.style.color = ok ? "#166534" : "#991b1b";
}

function activateTab(name){
  document.querySelectorAll(".tab").forEach(btn => btn.classList.toggle("active", btn.dataset.tab === name));
  document.querySelectorAll(".panel").forEach(p => p.classList.toggle("active", p.id === name));
}

function normalizeShiftValue(value){
  return String(value || "").replace(/^حصة العمل\s*/, "").replace(/^\(/, "").replace(/\)$/, "").trim();
}

function parseCrewText(value){
  return String(value || "")
    .split("||")
    .map(row => row.trim())
    .filter(Boolean)
    .map(row => {
      const [rank="", name="", number=""] = row.split("|");
      return { rank: rank.trim(), name: name.trim(), number: number.trim() };
    });
}

function serializeCrewList(items){
  return items
    .filter(item => item.rank || item.name || item.number)
    .map(item => [item.rank || "", item.name || "", item.number || ""].join("|"))
    .join("||");
}

function crewDisplay(item){
  return `${item.rank || ""} ${item.name || ""}`.trim();
}

function syncInspectorDatalist(){
  const root = $("inspectorsList");
  const existing = new Set(Array.from(root.querySelectorAll("option")).map(o => o.value));
  parseCrewText($("crewTeam").value).forEach(item => {
    const value = crewDisplay(item);
    if (value && !existing.has(value)){
      const opt = document.createElement("option");
      opt.value = value;
      root.appendChild(opt);
    }
  });
}

function renderCrewInspectorChoices(){
  const root = $("crewInspectorChoices");
  if (!root) return;
  const inspectorValue = $("inspector").value.trim();
  const current = inspectorValue ? inspectorValue.split("/").map(v => v.trim()).filter(Boolean) : [];
  const items = parseCrewText($("crewTeam").value);
  if (!items.length){
    root.innerHTML = `<div class="item">أضف عناصر الطاقم أولًا ثم اختر المعاينين منهم.</div>`;
    return;
  }
  root.innerHTML = items.map(item => {
    const value = crewDisplay(item);
    const active = current.includes(value) ? "active" : "";
    return `<button type="button" class="choice-chip ${active}" data-inspector="${escapeHtml(value)}">${escapeHtml(value)}</button>`;
  }).join("");
  root.querySelectorAll("[data-inspector]").forEach(btn => {
    btn.onclick = () => toggleInspector(btn.dataset.inspector);
  });
}

function toggleInspector(name){
  const input = $("inspector");
  let values = input.value.split("/").map(v => v.trim()).filter(Boolean);
  if (values.includes(name)){
    values = values.filter(v => v !== name);
  } else {
    values.push(name);
  }
  input.value = values.join(" / ");
  renderCrewInspectorChoices();
}

function renderCrewList(){
  const root = $("crewList");
  const items = parseCrewText($("crewTeam").value);
  if (!items.length){
    root.innerHTML = `<div class="item">لم تتم إضافة أي عنصر إلى الطاقم بعد.</div>`;
    return;
  }
  root.innerHTML = items.map((item, index) => `
    <div class="crew-member">
      <div class="meta">
        <strong>${escapeHtml(crewDisplay(item))}</strong>
        <div>الرقم المهني: ${escapeHtml(item.number || "-")}</div>
      </div>
      <button type="button" class="danger" data-del-crew="${index}">حذف</button>
    </div>
  `).join("");
  root.querySelectorAll("[data-del-crew]").forEach(btn => {
    btn.onclick = () => {
      const items = parseCrewText($("crewTeam").value);
      items.splice(Number(btn.dataset.delCrew), 1);
      $("crewTeam").value = serializeCrewList(items);
      renderCrewList();
      renderCrewInspectorChoices();
    };
  });
}

function addCrewMember(){
  const rank = $("crewRank").value.trim();
  const name = $("crewName").value.trim();
  const number = $("crewNumber").value.trim();
  if (!rank || !name || !number){
    return showMessage("يرجى إدخال الرتبة والاسم والرقم المهني قبل الإضافة");
  }
  const items = parseCrewText($("crewTeam").value);
  items.push({ rank, name, number });
  $("crewTeam").value = serializeCrewList(items);
  $("crewName").value = "";
  $("crewNumber").value = "";
  $("crewName").focus();
  renderCrewList();
  syncInspectorDatalist();
  renderCrewInspectorChoices();
}

function clearCrewList(){
  $("crewTeam").value = "";
  renderCrewList();
  renderCrewInspectorChoices();
}

function initCrewBuilder(){
  $("addCrewBtn").onclick = addCrewMember;
  $("clearCrewBtn").onclick = clearCrewList;
  $("inspector").addEventListener("input", renderCrewInspectorChoices);
  renderCrewList();
  renderCrewInspectorChoices();
}

function resetEntryHeaderToDefaults(){
  currentResumedReportId = null;
  updateResumeBanner();
}

function updateResumeBanner(){
  const banner = $("resumeBanner");
  if (!currentResumedReportId){
    banner.classList.add("hidden");
    banner.innerHTML = "";
    return;
  }
  banner.classList.remove("hidden");
  banner.innerHTML = `
    <div>أنت الآن في وضع <strong>استكمال التقرير رقم ${escapeHtml(currentResumedReportId)}</strong>. أي سطر تضيفه أو تعدله سيُحفظ داخل نفس التقرير.</div>
    <div class="actions">
      <button type="button" class="secondary" id="resumeGoArchiveBtn">الرجوع إلى الأرشيف</button>
    </div>
  `;
  $("resumeGoArchiveBtn").onclick = () => activateTab("archive");
}

async function loadHealth(){
  try {
    await api.get("/health");
    setStatus(true, "الخادم متصل");
  } catch {
    setStatus(false, "الخادم غير متصل");
  }
}

async function loadLists(){
  const lists = await api.get("/lists");
  const mapping = {
    receiptTypesList: lists.receipt_types,
    vehicleCategoriesList: lists.vehicle_categories,
    vehicleNamesList: lists.vehicle_names,
    violationsList: lists.violations,
    placesList: lists.places,
    inspectorsList: lists.inspectors
  };
  Object.entries(mapping).forEach(([id, items]) => {
    $(id).innerHTML = (items || []).map(v => `<option value="${escapeHtml(v)}"></option>`).join("");
  });
}

async function loadSettings(){
  const s = await api.get("/settings");
  $("cityLabel").value = s.city_label || "";
  $("documentDate").value = new Date().toISOString().slice(0,10);
  $("workShift").value = normalizeShiftValue(s.work_shift || "");
  $("security1").value = s.security_header_1 || "";
  $("security2").value = s.security_header_2 || "";
  $("security3").value = s.security_header_3 || "";
  $("directedTo").value = s.directed_to || "";
  $("crewLabelPrefix").value = s.crew_label_prefix || "";
  $("crewTeam").value = s.crew_team || "";
  $("subjectLine").value = s.subject_line || "";
  renderCrewList();
}

async function saveSettings(){
  const payload = {
    city_label: $("cityLabel").value.trim(),
    work_shift: $("workShift").value.trim(),
    security_header_1: $("security1").value.trim(),
    security_header_2: $("security2").value.trim(),
    security_header_3: $("security3").value.trim(),
    directed_to: $("directedTo").value.trim(),
    crew_label_prefix: $("crewLabelPrefix").value.trim(),
    crew_team: $("crewTeam").value.trim(),
    subject_line: $("subjectLine").value.trim()
  };
  await api.send("/settings", "POST", payload);
  showMessage("تم حفظ الإعدادات");
  await loadLists();
}

function formPayload(){
  return {
    receipt_type: $("receiptType").value.trim(),
    receipt_number: $("receiptNumber").value.trim(),
    vehicle_category: $("vehicleCategory").value.trim(),
    vehicle_name: $("vehicleName").value.trim(),
    vehicle_number: $("vehicleNumber").value.trim(),
    violation: $("violation").value.trim(),
    place: $("place").value.trim(),
    inspector: $("inspector").value.trim(),
    entry_time: $("entryTime").value || null,
    entry_date: $("entryDate").value || null
  };
}

function resetRecordForm(){
  currentEditId = null;
  ["receiptType","receiptNumber","vehicleCategory","vehicleName","vehicleNumber","violation","place","inspector","entryTime","entryDate"]
    .forEach(id => $(id).value = "");
  $("cancelEditBtn").classList.add("hidden");
}

async function saveRecord(){
  const payload = formPayload();
  if (!payload.receipt_type || !payload.vehicle_category || !payload.violation || !payload.place || !payload.inspector){
    return showMessage("يرجى ملء الحقول الأساسية");
  }
  if (currentEditId){
    await api.send(`/records/${currentEditId}`, "PUT", payload);
    showMessage("تم تعديل التدخل");
  } else {
    await api.send("/records", "POST", payload);
    showMessage("تم حفظ التدخل");
  }
  resetRecordForm();
  await Promise.all([loadOpenRecords(), loadLists(), loadStatsSummary(), loadOpenReportContext()]);
}

function editRecord(record){
  currentEditId = record.id;
  $("receiptType").value = record.receipt_type || "";
  $("receiptNumber").value = record.receipt_number || "";
  $("vehicleCategory").value = record.vehicle_category || "";
  $("vehicleName").value = record.vehicle_name || "";
  $("vehicleNumber").value = record.vehicle_number || "";
  $("violation").value = record.violation || "";
  $("place").value = record.place || "";
  $("inspector").value = record.inspector || "";
  $("entryTime").value = record.entry_time || "";
  $("entryDate").value = record.entry_date || "";
  $("cancelEditBtn").classList.remove("hidden");
  activateTab("entry");
  window.scrollTo({top:0,behavior:"smooth"});
}

async function deleteRecord(id){
  if (!confirm("هل تريد حذف هذا السطر؟")) return;
  await api.send(`/records/${id}`, "DELETE");
  await Promise.all([loadOpenRecords(), loadOpenReportContext()]);
}

async function loadOpenRecords(){
  const records = await api.get("/records");
  const body = $("openRecordsBody");
  if (!records.length){
    body.innerHTML = `<tr><td colspan="7" class="muted">لا توجد سطور مفتوحة حالياً</td></tr>`;
    return;
  }
  body.innerHTML = records.map((r, index) => `
    <tr>
      <td>${index + 1}</td>
      <td>${escapeHtml(r.vehicle_number || "-")}</td>
      <td>${escapeHtml(r.violation)}</td>
      <td>${escapeHtml(r.place)}</td>
      <td>${escapeHtml(r.inspector)}</td>
      <td>${escapeHtml(r.entry_date || "")}<br>${escapeHtml(r.entry_time || "")}</td>
      <td>
        <div class="actions">
          <button class="secondary" data-edit="${r.id}">تعديل</button>
          <button class="danger" data-del="${r.id}">حذف</button>
        </div>
      </td>
    </tr>
  `).join("");
  body.querySelectorAll("[data-edit]").forEach(btn => btn.onclick = () => editRecord(records.find(r => String(r.id) === String(btn.dataset.edit))));
  body.querySelectorAll("[data-del]").forEach(btn => btn.onclick = () => deleteRecord(btn.dataset.del));
}

async function closeReport(){
  if (!confirm("هل تريد إغلاق التقرير الحالي؟")) return;
  const payload = {
    document_date: $("documentDate").value || new Date().toISOString().slice(0,10),
    html_file: "",
    report_id: currentResumedReportId || null
  };
  const result = await api.send("/close-report", "POST", payload);
  currentResumedReportId = null;
  updateResumeBanner();
  showMessage(`تم إغلاق التقرير رقم ${result.report_number}`);
  await Promise.all([loadOpenRecords(), loadReports(), loadStatsSummary(), loadOpenReportContext()]);
  activateTab("archive");
  window.open(`/reports/${result.report_id}/pdf`, "_blank");
}

async function loadReports(){
  const reports = await api.get("/reports");
  const body = $("reportsBody");
  if (!reports.length){
    body.innerHTML = `<tr><td colspan="6" class="muted">لا توجد تقارير مؤرشفة</td></tr>`;
    return;
  }
  body.innerHTML = reports.map(r => `
    <tr>
      <td>${escapeHtml(r.report_number)}</td>
      <td>${escapeHtml(r.report_date || "")}</td>
      <td>${escapeHtml(r.work_shift || "")}</td>
      <td>${r.status === "closed" ? "مغلق" : "مفتوح للاستكمال"}</td>
      <td>${escapeHtml(r.records_count)}</td>
      <td>
        <div class="actions">
          <button class="secondary" data-view="${r.id}">عرض</button>
          <button class="secondary" data-print="${r.id}">طباعة</button>
          <button data-reopen="${r.id}">${r.status === "reopened" ? "مفتوح الآن" : "استكمال"}</button>
        </div>
      </td>
    </tr>
  `).join("");
  body.querySelectorAll("[data-view]").forEach(btn => btn.onclick = () => viewReport(btn.dataset.view));
  body.querySelectorAll("[data-print]").forEach(btn => btn.onclick = () => window.open(`/reports/${btn.dataset.print}/pdf`, "_blank"));
  body.querySelectorAll("[data-reopen]").forEach(btn => btn.onclick = () => reopenReport(btn.dataset.reopen));
}

async function viewReport(id){
  const report = await api.get(`/reports/${id}`);
  $("archiveDetails").innerHTML = `
    <div class="item">
      <strong>رقم التقرير:</strong> ${escapeHtml(report.report_number)}<br>
      <strong>تاريخ التقرير:</strong> ${escapeHtml(report.report_date || "")}<br>
      <strong>حصة العمل:</strong> ${escapeHtml(report.work_shift || "")}<br>
      <strong>عدد التدخلات:</strong> ${report.records.length}
    </div>
    ${report.records.map((r, i) => `
      <div class="item">
        <strong>التدخل ${i + 1}</strong><br>
        <strong>رقم المركبة:</strong> ${escapeHtml(r.vehicle_number || "-")}<br>
        <strong>المخالفة:</strong> ${escapeHtml(r.violation)}<br>
        <strong>المكان:</strong> ${escapeHtml(r.place)}<br>
        <strong>المعاين:</strong> ${escapeHtml(r.inspector)}<br>
        <strong>الوقت:</strong> ${escapeHtml(r.entry_date || "")} ${escapeHtml(r.entry_time || "")}
      </div>
    `).join("")}
  `;
}

function applyReportContextToForm(report){
  if (!report) return;
  const settings = report.settings || {};
  $("cityLabel").value = settings.city_label || $("cityLabel").value;
  $("documentDate").value = report.document_date || report.report_date || $("documentDate").value;
  $("workShift").value = normalizeShiftValue(report.work_shift || "");
  $("security1").value = settings.security_header_1 || $("security1").value;
  $("security2").value = settings.security_header_2 || $("security2").value;
  $("security3").value = settings.security_header_3 || $("security3").value;
  $("directedTo").value = settings.directed_to || $("directedTo").value;
  $("crewLabelPrefix").value = settings.crew_label_prefix || $("crewLabelPrefix").value;
  $("subjectLine").value = settings.subject_line || $("subjectLine").value;
  $("crewTeam").value = report.crew_team || "";
  renderCrewList();
  renderCrewInspectorChoices();
}

async function reopenReport(id){
  if (!confirm("سيتم فتح التقرير للاستكمال بنفس رقم التقرير. هل تريد المتابعة؟")) return;
  const result = await api.send(`/reports/${id}/reopen`, "POST");
  currentResumedReportId = result.report_id;
  const details = await api.get(`/reports/${id}`);
  applyReportContextToForm(details);
  updateResumeBanner();
  await Promise.all([loadOpenRecords(), loadReports(), loadStatsSummary()]);
  activateTab("entry");
  window.scrollTo({top:0,behavior:"smooth"});
  showMessage(`تم فتح التقرير رقم ${result.report_number} للاستكمال. يمكنك الآن إضافة السطور أو تعديلها ثم إغلاقه من جديد.`);
}

async function loadOpenReportContext(){
  const context = await api.get("/open-report-context");
  if (context.reopened_report){
    currentResumedReportId = context.reopened_report.id;
    applyReportContextToForm(context.reopened_report);
  } else {
    currentResumedReportId = null;
  }
  updateResumeBanner();
}

function renderStatCards(targetId, items, labelKey="name"){
  const root = $(targetId);
  if (!items.length){
    root.innerHTML = `<div class="item">لا توجد بيانات</div>`;
    return;
  }
  root.innerHTML = items.map(item => `<div class="item"><strong>${escapeHtml(item[labelKey])}</strong><br>العدد: ${escapeHtml(item.count)}</div>`).join("");
}

async function loadStats(){
  const params = new URLSearchParams();
  if ($("dateFrom").value) params.set("date_from", $("dateFrom").value);
  if ($("dateTo").value) params.set("date_to", $("dateTo").value);
  if ($("monthFilter").value) params.set("month", $("monthFilter").value);
  const data = await api.get(`/statistics?${params.toString()}`);
  $("statsSummary").innerHTML = Object.entries({
    "عدد التدخلات": data.summary.records_count,
    "عدد التقارير": data.summary.reports_count,
    "السيارات": data.summary.cars_count,
    "الدراجات النارية": data.summary.motorcycles_count,
    "الدراجات الثلاثية": data.summary.tricycles_count,
    "المركبات المتكررة": data.summary.repeat_vehicles_count
  }).map(([k,v]) => `<div class="stat-card"><div>${escapeHtml(k)}</div><div class="value">${escapeHtml(v)}</div></div>`).join("");
  renderStatCards("violationsStats", data.violations);
  renderStatCards("vehicleCategoriesStats", data.vehicle_categories);
  renderStatCards("repeatVehiclesStats", data.repeat_vehicles, "vehicle_number");
}

async function loadStatsSummary(){
  const data = await api.get("/statistics");
  $("summaryCards").innerHTML = Object.entries({
    "عدد التدخلات": data.summary.records_count,
    "عدد التقارير": data.summary.reports_count,
    "السيارات": data.summary.cars_count,
    "الدراجات": data.summary.motorcycles_count
  }).map(([k,v]) => `<div class="stat-card"><div>${escapeHtml(k)}</div><div class="value">${escapeHtml(v)}</div></div>`).join("");
}

async function searchVehicle(){
  const value = $("vehicleSearchInput").value.trim();
  if (!value) return showMessage("أدخل رقم المركبة");
  const data = await api.get(`/vehicle-history?vehicle_number=${encodeURIComponent(value)}`);
  const root = $("vehicleHistoryResult");
  if (!data.history.length){
    root.innerHTML = `<div class="item">لم يتم العثور على أي مخالفة مسجلة لهذه المركبة.</div>`;
    return;
  }
  root.innerHTML = data.history.map(item => `
    <div class="item">
      <strong>رقم التقرير:</strong> ${escapeHtml(item.report_number || "-")}<br>
      <strong>التاريخ:</strong> ${escapeHtml(item.entry_date || "")} ${escapeHtml(item.entry_time || "")}<br>
      <strong>المخالفة:</strong> ${escapeHtml(item.violation)}<br>
      <strong>المكان:</strong> ${escapeHtml(item.place)}<br>
      <strong>المعاين:</strong> ${escapeHtml(item.inspector)}
    </div>
  `).join("");
}

document.querySelectorAll(".tab").forEach(btn => btn.onclick = () => activateTab(btn.dataset.tab));
initCrewBuilder();
$("saveSettingsBtn").onclick = saveSettings;
$("saveRecordBtn").onclick = saveRecord;
$("cancelEditBtn").onclick = resetRecordForm;
$("refreshOpenBtn").onclick = loadOpenRecords;
$("closeReportBtn").onclick = closeReport;
$("loadStatsBtn").onclick = loadStats;
$("vehicleSearchBtn").onclick = searchVehicle;

(async function init(){
  try {
    await loadHealth();
    await Promise.all([
      loadLists(),
      loadSettings(),
      loadOpenRecords(),
      loadReports(),
      loadStatsSummary(),
      loadOpenReportContext()
    ]);
  } catch (e) {
    console.error(e);
    showMessage(e.message || "حدث خطأ أثناء تحميل البيانات");
  }
})();
