"use strict";

const byId = (name) => document.getElementById(name);
const form = byId("plan-form");
const fileInput = byId("source");
const targetFieldset = byId("targets");
const ratioInputs = [...targetFieldset.querySelectorAll("input")];
const download = byId("download");
const percent = new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 1 });
const emptyText = "Chọn bảng phân công để xem lịch dạy.";
const readyText = "Đã đọc bảng phân công. Bấm Tạo đề xuất để xem kết quả.";
const excelMime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
let downloadUrl;
let imported;
let scheduleFile;
let extractedFile;
let extractedUrl;
let inspection = 0;
let overviewRows = [];

function mode() {
  return form.querySelector('input[name="mode"]:checked').value;
}

function updateTargets() {
  const custom = mode() === "custom";
  targetFieldset.hidden = !custom;
  targetFieldset.disabled = !custom;
  const total = ratioInputs.reduce((sum, input) => sum + input.valueAsNumber, 0);
  let note = "Tỷ lệ tính theo số tiết TTNT được phân công.";
  if (Number.isFinite(total) && total > 0 && Math.abs(total - 100) > 0.001) {
    note = `Tổng ${percent.format(total)}. Chương trình sẽ quy đổi về 100%.`;
  }
  byId("target-note").textContent = note;
}

function setError(message = "") {
  byId("error-message").textContent = message;
  byId("error-message").hidden = !message;
}

function showStaff(data, result) {
  const summary = byId("staff-summary");
  const table = byId("staff-results");
  table.replaceChildren();
  byId("staff-unit").textContent = data.multi_group_teachers ? "Tải quy đổi (tiết/tuần)"
    : data.teaching_unit === "week" ? "Đang dạy (tiết/tuần)" : "Đang dạy (tiết/năm)";
  const assigned = new Map(result.groups.map((group) => [group.code, group.periods]));
  for (const item of data.staff_groups) {
    const row = table.insertRow();
    const periods = item.periods === null ? "—" : `${item.partial_load ? "≥ " : ""}${percent.format(item.periods)}`;
    const values = [item.name, item.teachers, periods, assigned.get(item.code) ?? "—"];
    for (const value of values) row.insertCell().textContent = value;
  }
  const notes = [];
  if (data.kind === "weekly" && !data.recognized_teachers) notes.push("Cần xác nhận đội ngũ và quỹ tiết theo nhóm.");
  if (data.unknown_teachers) notes.push(`Có ${data.unknown_teachers} giáo viên chưa xác định được nhóm.`);
  if (data.multi_group_teachers) notes.push(`Có ${data.multi_group_teachers} giáo viên dạy ở nhiều nhóm. Tải của họ được chia khi tính đề xuất.`);
  if (data.unnamed_rows) notes.push(`Có ${data.unnamed_rows} dòng thiếu tên hoặc mã giáo viên.`);
  if (data.incomplete_teachers) notes.push(`Có ${data.incomplete_teachers} giáo viên có tải dạy chưa đầy đủ.`);
  byId("staff-note").textContent = notes.join(" ");
  byId("staff-note").hidden = !notes.length;
  summary.open = true;
  summary.hidden = false;
}

async function sendFile(route, file, key = "") {
  const headers = { "Content-Type": "application/octet-stream" };
  if (key) headers["X-OpenAI-Key"] = key;
  const response = await fetch(route, {
    method: "POST", headers, body: file,
  });
  if (!response.headers.get("Content-Type")?.includes("application/json")) {
    const errors = {
      404: "Bản web chưa kết nối với API xử lý tệp.",
      413: "Tệp vượt giới hạn tải lên của phiên bản đang dùng. Hãy chọn tệp nhỏ hơn.",
      504: "Máy chủ hết thời gian xử lý. Hãy thử với tệp nhỏ hơn.",
    };
    throw new Error(errors[response.status] || `Máy chủ trả về phản hồi không đọc được (HTTP ${response.status}).`);
  }
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Chưa xử lý được tệp Excel.");
  return data;
}

function checkFile(file) {
  if (!file || !/\.(pdf|xlsx|xls|docx|doc|csv|tsv|txt|png|jpg|jpeg|webp)$/i.test(file.name)) {
    return "Hãy chọn PDF, Excel, Word, tệp văn bản hoặc ảnh được hỗ trợ.";
  }
  if (!file.size || file.size > 12 * 1024 * 1024) return "Hãy chọn tệp có dung lượng từ 1 byte đến 12 MB.";
  return "";
}

async function inspectWorkbook(file, request) {
  imported = undefined;
  scheduleFile = undefined;
  byId("generate").disabled = true;
  clearResult("Đang đọc bảng phân công…");
  setError();
  byId("file-info").textContent = "Đang đọc bảng phân công…";
  byId("file-info").hidden = false;
  try {
    const details = await sendFile("/api/kiem-tra-tep", file);
    if (request !== inspection) return;
    imported = details;
    scheduleFile = file;
    if (details.kind === "weekly") {
      const count = details.has_teacher ? ` · ${details.recognized_teachers} giáo viên đã nhận diện nhóm` : "";
      byId("file-info").textContent = `${details.sheet} · ${details.class_count} lớp${count}`;
    } else {
      byId("file-info").textContent = `Đã đọc ${details.class_count} lớp từ tệp phân công.`;
    }
    byId("generate").disabled = false;
    clearResult();
    return true;
  } catch (error) {
    if (request !== inspection) return;
    byId("file-info").hidden = true;
    clearResult();
    setError(error.message);
    return false;
  }
}

function clearExtraction() {
  if (extractedUrl) URL.revokeObjectURL(extractedUrl);
  extractedUrl = undefined;
  extractedFile = undefined;
  byId("extracted").hidden = true;
  byId("extracted-rows").replaceChildren();
  byId("extracted-warnings").replaceChildren();
  byId("save-extracted").removeAttribute("href");
  byId("use-extracted").textContent = "Dùng dữ liệu này";
}

fileInput.addEventListener("change", async () => {
  const request = ++inspection;
  const [file] = fileInput.files;
  byId("selected-file").textContent = file?.name || "Chọn tệp phân công";
  imported = undefined;
  scheduleFile = undefined;
  byId("generate").disabled = true;
  byId("file-info").hidden = true;
  byId("ai-reader").hidden = true;
  clearResult();
  clearExtraction();
  setError();
  if (!file) return;
  const issue = checkFile(file);
  if (issue) {
    setError(issue);
    return;
  }
  const name = file.name.toLowerCase();
  if (name.endsWith(".pdf")) {
    byId("file-info").hidden = false;
    byId("file-info").textContent = "Đang đọc bảng PDF trên máy…";
    try {
      const result = await sendFile("/api/doc-pdf", file);
      if (request !== inspection) return;
      if (result?.workbook) {
        showExtraction(result, "PDF đọc trên máy");
        await useExtracted();
        return;
      }
      byId("file-info").textContent = "Chọn Trích xuất bằng OpenAI cho PDF này.";
    } catch (error) {
      if (request !== inspection) return;
      byId("file-info").hidden = true;
      setError(error.message);
    }
  }
  byId("ai-reader").hidden = false;
  const excel = name.endsWith(".xlsx");
  byId("ai-reader").open = !excel;
  if (excel && !(await inspectWorkbook(file, request)) && request === inspection) {
    byId("ai-reader").open = true;
  }
});

function workbookBytes(value) {
  return Uint8Array.from(atob(value), (character) => character.charCodeAt(0));
}

function showExtraction(result, method = "OpenAI") {
  byId("extracted").hidden = false;
  byId("extracted-count").textContent = result.rows.length
    ? `${method} · ${result.rows.length} dòng` : "Chưa tìm thấy bảng phân công";
  const review = byId("extracted-review");
  review.hidden = !result.warnings.length;
  review.textContent = result.rows.length
    ? `${result.warnings.length} mục cần đối chiếu trước khi áp dụng.`
    : "Mở chi tiết đối chiếu hoặc chọn tệp khác.";
  byId("extracted-details").hidden = !result.warnings.length;
  byId("extracted-details").open = false;
  byId("extracted-preview").hidden = !result.workbook;
  byId("extracted-preview").open = false;
  const warnings = byId("extracted-warnings");
  for (const message of result.warnings) {
    const item = document.createElement("li");
    item.textContent = message;
    warnings.append(item);
  }
  byId("extracted-actions").hidden = !result.workbook;
  byId("use-extracted").disabled = !result.workbook;
  if (!result.workbook) return;

  for (const item of result.rows) {
    const row = byId("extracted-rows").insertRow();
    const values = [item.teacher, item.subject, item.classes.join(", "), item.class_count,
      item.per_class_week, item.periods_week, item.source];
    for (const value of values) row.insertCell().textContent = value ?? "";
  }
  extractedFile = new File([workbookBytes(result.workbook)], "phan_cong_da_chuan_hoa.xlsx", { type: excelMime });
  extractedUrl = URL.createObjectURL(extractedFile);
  byId("save-extracted").href = extractedUrl;
}

byId("extract").addEventListener("click", async () => {
  const [file] = fileInput.files;
  const issue = checkFile(file);
  if (issue) {
    setError(issue);
    return;
  }
  const extension = file.name.split(".").pop().toLowerCase();
  const request = ++inspection;
  const keyInput = byId("openai-key");
  const key = keyInput.value.trim();
  keyInput.value = "";
  setError();
  clearExtraction();
  clearResult();
  byId("settings").disabled = true;
  byId("generate").disabled = true;
  byId("extract").textContent = "Đang trích xuất và đối chiếu…";
  let useImmediately = false;
  try {
    const result = await sendFile(`/api/trich-xuat?dinh_dang=${extension}`, file, key);
    if (request !== inspection) return;
    if (result.workbook) {
      imported = undefined;
      scheduleFile = undefined;
      byId("file-info").hidden = true;
    }
    showExtraction(result);
    useImmediately = Boolean(result.workbook && !result.warnings.length);
  } catch (error) {
    if (request === inspection) setError(error.message);
  } finally {
    byId("settings").disabled = false;
    byId("generate").disabled = !scheduleFile;
    byId("extract").textContent = "Trích xuất bằng OpenAI";
  }
  if (useImmediately && request === inspection) await useExtracted();
});

async function useExtracted() {
  if (!extractedFile) return;
  const request = ++inspection;
  const button = byId("use-extracted");
  button.disabled = true;
  const ready = await inspectWorkbook(extractedFile, request);
  if (request !== inspection) return;
  button.disabled = Boolean(ready);
  if (ready) button.textContent = "Đang dùng bảng này";
}

byId("use-extracted").addEventListener("click", useExtracted);

function clearResult(message = scheduleFile ? readyText : emptyText) {
  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = undefined;
  download.hidden = true;
  download.removeAttribute("href");
  byId("plan-result").hidden = true;
  byId("staff-summary").hidden = true;
  byId("overview").hidden = true;
  byId("empty-result").textContent = message;
  byId("empty-result").hidden = false;
}

function drawOverview() {
  const table = byId("overview-rows");
  const grade = byId("overview-grade").value;
  table.replaceChildren();
  for (const item of overviewRows) {
    if (grade !== "all" && String(item.grade) !== grade) continue;
    const row = table.insertRow();
    for (const value of [item.grade, item.title, item.group, item.note]) {
      row.insertCell().textContent = value;
    }
  }
}

byId("overview-grade").addEventListener("change", drawOverview);

function displayResult(result, custom) {
  if (result.workbook) {
    downloadUrl = URL.createObjectURL(new Blob([workbookBytes(result.workbook)], { type: excelMime }));
    download.href = downloadUrl;
    download.hidden = false;
  }
  byId("empty-result").hidden = true;
  byId("plan-result").hidden = false;
  byId("result-count").textContent = `${result.assigned}/${result.total} tiết có nhóm phụ trách`;
  const grades = [...new Set(result.overview.map((row) => row.grade))];
  byId("result-classes").textContent = `${grades.length} khối · ${result.classes} lớp`
    + (result.pending ? ` · ${result.pending} tiết cần xác nhận` : "");

  const advice = byId("advice-items");
  advice.replaceChildren();
  for (const message of result.advice) {
    const item = document.createElement("li");
    item.textContent = message;
    advice.append(item);
  }

  const groups = byId("group-results");
  groups.replaceChildren();
  const formatPercent = (value) => value === null ? "—" : `${percent.format(value)}%`;
  for (const item of result.groups) {
    const card = document.createElement("section");
    card.className = "group-metric";
    card.dataset.group = item.code;
    const title = document.createElement("h3");
    title.textContent = item.name;
    const count = item.quota === null ? item.periods : `${item.periods} / ${item.quota}`;
    const total = document.createElement("strong");
    total.textContent = `${count} tiết`;
    const ratio = document.createElement("p");
    ratio.textContent = custom
      ? `${formatPercent(item.actual)} · mục tiêu ${formatPercent(item.target)}`
      : formatPercent(item.actual);
    const basis = document.createElement("p");
    basis.className = "group-basis";
    basis.textContent = `${item.periods - item.alternative_periods} ưu tiên · ${item.alternative_periods} dạy thay`;
    card.append(title, total, ratio, basis);
    groups.append(card);
  }

  const notes = [];
  if (result.assigned < result.total) {
    notes.push(`Còn ${result.total - result.assigned} tiết chưa phân công. Khi các tiết này có nhóm phụ trách, nút tải Excel sẽ xuất hiện.`);
  }
  if (result.shared_capacity) notes.push("Quỹ của giáo viên dạy nhiều nhóm được dùng chung khi tính phương án.");
  byId("result-note").textContent = notes.join(" ");
  byId("result-note").hidden = !notes.length;

  overviewRows = result.overview;
  const filter = byId("overview-grade");
  filter.replaceChildren();
  for (const grade of ["all", ...grades]) {
    const option = document.createElement("option");
    option.value = String(grade);
    option.textContent = grade === "all" ? "Tất cả" : `Khối ${grade}`;
    filter.append(option);
  }
  filter.value = "all";
  byId("overview").hidden = !overviewRows.length;
  drawOverview();
}

form.addEventListener("input", () => {
  updateTargets();
  setError();
  clearResult();
});

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  const file = scheduleFile;
  const custom = mode() === "custom";
  setError();
  if (!imported || !file) {
    setError("Hãy đọc tệp Excel hoặc chọn dùng bảng đã trích xuất trước.");
    return;
  }
  if (custom && ratioInputs.every((input) => input.valueAsNumber === 0)) {
    setError("Ít nhất một nhóm cần có tỷ lệ lớn hơn 0.");
    return;
  }

  const params = new URLSearchParams({ mode: mode() });
  if (custom) ratioInputs.forEach((input) => params.set(input.name, input.value));
  byId("settings").disabled = true;
  byId("generate").disabled = true;
  byId("generate").textContent = "Đang tính…";
  clearResult("Đang tính phương án phân công…");
  try {
    const result = await sendFile(`/api/phan-cong?${params}`, file);
    displayResult(result, custom);
    showStaff(imported, result);
  } catch (error) {
    clearResult();
    setError(error.message);
  } finally {
    byId("settings").disabled = false;
    byId("generate").disabled = false;
    byId("generate").textContent = "Tạo đề xuất";
  }
});

updateTargets();
