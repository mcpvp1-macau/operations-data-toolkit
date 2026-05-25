const TEMPLATE_HEADERS = [
  "Owner",
  "Channel",
  "Link",
  "LandingPage",
  "Model",
  "AID",
  "Campaign",
  "Content",
  "LaunchDate",
  "ReportDate",
  "ViewsPer24Hours",
  "ViewsPer48Hours",
  "ViewsPer7Days",
  "ViewsBeforePromotion",
  "ViewsAfterPromotion",
  "EngagementsPer24Hours",
  "EngagementsPer48Hours",
  "EngagementsPer7Days",
  "EngagementsBeforePromotion",
  "EngagementsAfterPromotion",
  "ImpressionsPer24Hours",
  "ImpressionsPer48Hours",
  "ImpressionsPer7Days",
  "ImpressionsBeforePromotion",
  "ImpressionsAfterPromotion",
  "WeiboVideoViews",
];

const DAILY_HEADERS = ["Owner", "Channel", "ReportDate", "Followers"];

const REQUIRED_SOURCE_HEADERS = [
  "发布时间",
  "发布内容",
  "24h:播放量",
  "48h:播放量",
  "7天:播放量",
  "24h:互动总量",
  "48h:互动总量",
  "7天:互动总量",
];

const MAPPING_NOTES = [
  ["Owner", "固定 MB"],
  ["Channel", "固定 Douyin"],
  ["Link", "无来源，留空"],
  ["LandingPage", "无来源，留空"],
  ["Model", "样例为空，留空"],
  ["AID", "无来源，留空"],
  ["Campaign", "页面输入值"],
  ["Content", "发布内容，去换行"],
  ["LaunchDate", "发布时间"],
  ["ReportDate", "页面 ReportDate"],
  ["ViewsPer24Hours", "24h:播放量"],
  ["ViewsPer48Hours", "48h:播放量"],
  ["ViewsPer7Days", "7天:播放量"],
  ["EngagementsPer24Hours", "24h:互动总量"],
  ["EngagementsPer48Hours", "48h:互动总量"],
  ["EngagementsPer7Days", "7天:互动总量"],
  ["Promotion / Impressions / Weibo", "无样例来源，留空"],
];

const state = {
  rawRows: [],
  rows: [],
  filtered: [],
  followerRows: [],
  file: null,
};

const els = {
  sourceFile: document.querySelector("#sourceFile"),
  fileName: document.querySelector("#fileName"),
  yearInput: document.querySelector("#yearInput"),
  campaignInput: document.querySelector("#campaignInput"),
  startDate: document.querySelector("#startDate"),
  endDate: document.querySelector("#endDate"),
  reportDate: document.querySelector("#reportDate"),
  autoReport: document.querySelector("#autoReport"),
  exportButton: document.querySelector("#exportButton"),
  resetButton: document.querySelector("#resetButton"),
  sourceCount: document.querySelector("#sourceCount"),
  matchedCount: document.querySelector("#matchedCount"),
  blankColumnCount: document.querySelector("#blankColumnCount"),
  previewBody: document.querySelector("#previewBody"),
  notice: document.querySelector("#notice"),
  rangeLabel: document.querySelector("#rangeLabel"),
  outputName: document.querySelector("#outputName"),
  libraryStatus: document.querySelector("#libraryStatus"),
  mappingGrid: document.querySelector("#mappingGrid"),
  followerDate: document.querySelector("#followerDate"),
  followerCount: document.querySelector("#followerCount"),
  addFollowerRow: document.querySelector("#addFollowerRow"),
  exportDailyButton: document.querySelector("#exportDailyButton"),
  resetDailyButton: document.querySelector("#resetDailyButton"),
  dailyPreviewBody: document.querySelector("#dailyPreviewBody"),
  dailyOutputName: document.querySelector("#dailyOutputName"),
  dailyRowCount: document.querySelector("#dailyRowCount"),
  dailyTitleDate: document.querySelector("#dailyTitleDate"),
  dailyRangeLabel: document.querySelector("#dailyRangeLabel"),
};

init();

function init() {
  renderMapping();
  els.blankColumnCount.textContent = countAlwaysBlankColumns();
  els.sourceFile.addEventListener("change", handleFileChange);
  els.yearInput.addEventListener("input", reparseWithCurrentYear);
  els.startDate.addEventListener("change", handleRangeChange);
  els.endDate.addEventListener("change", handleRangeChange);
  els.reportDate.addEventListener("change", () => {
    els.autoReport.checked = false;
    updateOutputName();
    render();
  });
  els.autoReport.addEventListener("change", handleRangeChange);
  els.campaignInput.addEventListener("input", render);
  els.exportButton.addEventListener("click", exportCsv);
  els.resetButton.addEventListener("click", resetAll);
  els.followerDate.addEventListener("change", renderDaily);
  els.followerCount.addEventListener("input", renderDaily);
  els.addFollowerRow.addEventListener("click", addFollowerRow);
  els.exportDailyButton.addEventListener("click", exportDailyCsv);
  els.resetDailyButton.addEventListener("click", resetDaily);

  if (!window.XLSX) {
    setNotice("XLSX 解析库未加载，请检查网络后刷新页面。", "error");
    els.libraryStatus.textContent = "解析库未加载";
  } else {
    els.libraryStatus.textContent = "准备就绪";
  }

  setDefaultFollowerDate();
  renderDaily();
}

async function handleFileChange(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  state.file = file;
  els.fileName.textContent = file.name;
  const inferredYear = inferYearFromFileName(file.name);
  if (inferredYear) els.yearInput.value = inferredYear;

  try {
    const matrix = await readSpreadsheet(file);
    const { headers, rows } = matrixToObjects(matrix);
    const missing = REQUIRED_SOURCE_HEADERS.filter((header) => !headers.includes(header));
    if (missing.length) {
      throw new Error(`缺少必要字段：${missing.join("、")}`);
    }

    state.rawRows = rows;
    reparseWithCurrentYear({ keepRange: false });
    setNotice("数据已读取，已按发布时间生成预览。", "good");
  } catch (error) {
    state.rawRows = [];
    state.rows = [];
    state.filtered = [];
    setNotice(error.message || "读取失败。", "error");
    render();
  }
}

async function readSpreadsheet(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) throw new Error("未找到工作表。");
  const sheet = workbook.Sheets[sheetName];
  return XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    raw: false,
    blankrows: false,
  });
}

function matrixToObjects(matrix) {
  const headerRowIndex = matrix.findIndex((row) =>
    row.some((cell) => String(cell).trim() === "发布时间"),
  );
  if (headerRowIndex === -1) throw new Error("未找到表头行：发布时间。");

  const headers = matrix[headerRowIndex].map((cell) => String(cell).trim());
  const rows = matrix
    .slice(headerRowIndex + 1)
    .map((row, index) => {
      const item = { __rowNumber: headerRowIndex + index + 2 };
      headers.forEach((header, columnIndex) => {
        if (header) item[header] = row[columnIndex] ?? "";
      });
      return item;
    })
    .filter((row) => String(row["发布时间"] || "").trim() || String(row["发布内容"] || "").trim());

  return { headers, rows };
}

function reparseWithCurrentYear(options = { keepRange: true }) {
  const year = Number(els.yearInput.value) || new Date().getFullYear();
  state.rows = state.rawRows
    .map((row) => {
      const publishDate = parsePublishDate(row["发布时间"], year);
      return {
        ...row,
        __publishDate: publishDate,
        __launchSerial: publishDate ? excelSerialDate(publishDate) : "",
      };
    })
    .filter((row) => row.__publishDate);

  if (!options.keepRange) setDefaultRange();
  applyFilter();
  render();
}

function setDefaultRange() {
  if (!state.rows.length) return;
  const dates = state.rows.map((row) => row.__publishDate).sort((a, b) => a - b);
  const end = dates[dates.length - 1];
  const start = addDays(end, -6);
  els.startDate.value = toDateInputValue(start);
  els.endDate.value = toDateInputValue(end);
  updateReportDate();
}

function handleRangeChange() {
  if (els.autoReport.checked) updateReportDate();
  applyFilter();
  render();
}

function applyFilter() {
  const start = els.startDate.value;
  const end = els.endDate.value;

  state.filtered = state.rows.filter((row) => {
    const key = toDateInputValue(row.__publishDate);
    if (start && key < start) return false;
    if (end && key > end) return false;
    return true;
  });

  updateOutputName();
}

function render() {
  els.sourceCount.textContent = state.rows.length;
  els.matchedCount.textContent = state.filtered.length;
  els.exportButton.disabled = state.filtered.length === 0 || !els.reportDate.value;

  if (!state.rows.length) {
    els.rangeLabel.textContent = "上传数据后选择周报范围";
    renderEmpty("暂无数据");
    return;
  }

  const start = els.startDate.value || "未设定";
  const end = els.endDate.value || "未设定";
  els.rangeLabel.textContent = `${start} 至 ${end}`;

  if (!state.filtered.length) {
    renderEmpty("当前范围没有可导出的内容");
    return;
  }

  const html = state.filtered
    .map((row) => {
      const exportRow = buildClientRow(row);
      return `<tr>
        <td>${escapeHtml(formatDisplayDate(row.__publishDate))}</td>
        <td><span class="content-cell">${escapeHtml(exportRow.Content)}</span></td>
        <td>${escapeHtml(exportRow.ViewsPer24Hours)}</td>
        <td>${escapeHtml(exportRow.ViewsPer48Hours)}</td>
        <td>${escapeHtml(exportRow.ViewsPer7Days)}</td>
        <td>${escapeHtml(exportRow.EngagementsPer24Hours)}</td>
        <td>${escapeHtml(exportRow.EngagementsPer48Hours)}</td>
        <td>${escapeHtml(exportRow.EngagementsPer7Days)}</td>
      </tr>`;
    })
    .join("");

  els.previewBody.innerHTML = html;
}

function renderEmpty(message) {
  els.previewBody.innerHTML = `<tr><td colspan="8" class="empty-state">${escapeHtml(message)}</td></tr>`;
}

function renderMapping() {
  els.mappingGrid.innerHTML = MAPPING_NOTES.map(
    ([target, source]) =>
      `<div class="mapping-item"><strong>${escapeHtml(target)}</strong><span>${escapeHtml(source)}</span></div>`,
  ).join("");
}

function addFollowerRow() {
  const date = parseDateInput(els.followerDate.value);
  const followers = cleanInteger(els.followerCount.value);

  if (!date) {
    setDailyRangeLabel("请选择粉丝日期。");
    return;
  }

  if (!followers) {
    setDailyRangeLabel("请输入粉丝数。");
    return;
  }

  state.followerRows.push({
    id: `${Date.now()}-${Math.random().toString(16).slice(2)}`,
    date: toDateInputValue(date),
    followers,
  });

  state.followerRows.sort((a, b) => a.date.localeCompare(b.date));
  els.followerCount.value = "";
  els.followerDate.value = toDateInputValue(addDays(date, 1));
  renderDaily();
}

function removeFollowerRow(id) {
  state.followerRows = state.followerRows.filter((row) => row.id !== id);
  renderDaily();
}

function resetDaily() {
  state.followerRows = [];
  setDefaultFollowerDate();
  els.followerCount.value = "";
  renderDaily();
}

function renderDaily() {
  els.dailyRowCount.textContent = state.followerRows.length;
  els.exportDailyButton.disabled = state.followerRows.length === 0;
  els.dailyOutputName.textContent = buildDailyOutputName();
  els.dailyTitleDate.textContent = getDailyTitleDateLabel();

  if (!state.followerRows.length) {
    els.dailyPreviewBody.innerHTML = `<tr><td colspan="5" class="empty-state">暂无日报数据</td></tr>`;
    setDailyRangeLabel("粉丝日期会写入 ReportDate；文件名日期为最大粉丝日期 + 1");
    return;
  }

  const rows = state.followerRows.map(buildDailyRow);
  els.dailyPreviewBody.innerHTML = rows
    .map(
      (row, index) => `<tr>
        <td>${escapeHtml(row.Owner)}</td>
        <td>${escapeHtml(row.Channel)}</td>
        <td>${escapeHtml(formatDailyReportDate(row.__date))}</td>
        <td>${escapeHtml(row.Followers)}</td>
        <td>
          <button class="icon-button" type="button" data-remove-follower="${escapeHtml(state.followerRows[index].id)}" title="删除">
            <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12" /></svg>
          </button>
        </td>
      </tr>`,
    )
    .join("");

  els.dailyPreviewBody.querySelectorAll("[data-remove-follower]").forEach((button) => {
    button.addEventListener("click", () => removeFollowerRow(button.dataset.removeFollower));
  });

  const first = rows[0].__date;
  const last = rows[rows.length - 1].__date;
  setDailyRangeLabel(
    first.getTime() === last.getTime()
      ? `粉丝日期 ${toDateInputValue(first)}；文件名日期 ${formatCompactDate(addDays(last, 1))}`
      : `粉丝日期 ${toDateInputValue(first)} 至 ${toDateInputValue(last)}；文件名日期 ${formatCompactDate(addDays(last, 1))}`,
  );
}

function buildDailyRow(source) {
  const date = parseDateInput(source.date);
  return {
    Owner: "MB",
    Channel: "Douyin",
    ReportDate: String(excelSerialDate(date)),
    Followers: source.followers,
    __date: date,
  };
}

function exportDailyCsv() {
  const rows = state.followerRows.map(buildDailyRow);
  const csv = toCsv([DAILY_HEADERS, ...rows.map((row) => DAILY_HEADERS.map((header) => row[header] ?? ""))]);
  downloadCsv(csv, buildDailyOutputName());
}

function buildDailyOutputName() {
  const latest = getLatestFollowerDate();
  const suffix = latest ? formatCompactDate(addDays(latest, 1)) : "YYYYMMDD";
  return `Social_Data_Template_Followers_OfficialAccount_Daily_DOUYIN_${suffix}.csv`;
}

function getLatestFollowerDate() {
  const dates = state.followerRows
    .map((row) => parseDateInput(row.date))
    .filter(Boolean)
    .sort((a, b) => a - b);
  return dates[dates.length - 1] || null;
}

function getDailyTitleDateLabel() {
  const latest = getLatestFollowerDate();
  return latest ? formatCompactDate(addDays(latest, 1)) : "--";
}

function setDailyRangeLabel(message) {
  els.dailyRangeLabel.textContent = message;
}

function setDefaultFollowerDate() {
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  els.followerDate.value = toDateInputValue(addDays(today, -1));
}

function buildClientRow(source) {
  const row = Object.fromEntries(TEMPLATE_HEADERS.map((header) => [header, ""]));
  row.Owner = "MB";
  row.Channel = "Douyin";
  row.Campaign = els.campaignInput.value.trim() || "2026品牌日常传播";
  row.Content = normalizeContent(source["发布内容"]);
  row.LaunchDate = String(source.__launchSerial || "");
  row.ReportDate = String(excelSerialDate(parseDateInput(els.reportDate.value)));
  row.ViewsPer24Hours = cleanNumber(source["24h:播放量"]);
  row.ViewsPer48Hours = cleanNumber(source["48h:播放量"]);
  row.ViewsPer7Days = cleanNumber(source["7天:播放量"]);
  row.EngagementsPer24Hours = cleanNumber(source["24h:互动总量"]);
  row.EngagementsPer48Hours = cleanNumber(source["48h:互动总量"]);
  row.EngagementsPer7Days = cleanNumber(source["7天:互动总量"]);
  return row;
}

function exportCsv() {
  const rows = state.filtered.map(buildClientRow);
  const csv = toCsv([TEMPLATE_HEADERS, ...rows.map((row) => TEMPLATE_HEADERS.map((h) => row[h] ?? ""))]);
  downloadCsv(csv, buildOutputName());
}

function resetAll() {
  state.rawRows = [];
  state.rows = [];
  state.filtered = [];
  state.file = null;
  els.sourceFile.value = "";
  els.fileName.textContent = ".xlsx / .xls / .csv";
  els.startDate.value = "";
  els.endDate.value = "";
  els.reportDate.value = "";
  els.autoReport.checked = true;
  els.campaignInput.value = "2026品牌日常传播";
  els.libraryStatus.textContent = window.XLSX ? "准备就绪" : "解析库未加载";
  els.outputName.textContent = "Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_YYYYMMDD.csv";
  setNotice("表头将保持客户模板 26 列；Link、Model、AID、推广前后与曝光相关字段按确认规则留空。");
  render();
}

function setNotice(message, type = "") {
  els.notice.textContent = message;
  els.notice.className = `notice${type ? ` ${type}` : ""}`;
}

function updateReportDate() {
  if (!els.endDate.value) return;
  els.reportDate.value = toDateInputValue(addDays(parseDateInput(els.endDate.value), 8));
  updateOutputName();
}

function updateOutputName() {
  els.outputName.textContent = buildOutputName();
}

function buildOutputName() {
  const report = parseDateInput(els.reportDate.value);
  const suffix = report ? formatCompactDate(report) : "YYYYMMDD";
  return `Social_Data_Template_Content_OfficialAccount_Weekly_DOUYIN_${suffix}.csv`;
}

function inferYearFromFileName(name) {
  const match = String(name).match(/20\d{2}/);
  return match ? Number(match[0]) : null;
}

function parsePublishDate(value, year) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return new Date(year || value.getFullYear(), value.getMonth(), value.getDate());
  }

  if (typeof value === "number" && value > 30000) {
    const date = excelSerialToDate(value);
    return new Date(year || date.getFullYear(), date.getMonth(), date.getDate());
  }

  const text = String(value ?? "")
    .replace(/\s+/g, " ")
    .trim();
  if (!text) return null;

  const chineseMatch = text.match(/(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (chineseMatch) {
    return new Date(Number(year), Number(chineseMatch[1]) - 1, Number(chineseMatch[2]));
  }

  const isoMatch = text.match(/(20\d{2})[-/年.](\d{1,2})[-/月.](\d{1,2})/);
  if (isoMatch) {
    return new Date(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3]));
  }

  return null;
}

function parseDateInput(value) {
  if (!value) return null;
  const [year, month, day] = value.split("-").map(Number);
  if (!year || !month || !day) return null;
  return new Date(year, month - 1, day);
}

function excelSerialDate(date) {
  if (!date) return "";
  const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
  const base = Date.UTC(1899, 11, 30);
  return Math.round((utc - base) / 86400000);
}

function excelSerialToDate(serial) {
  const base = Date.UTC(1899, 11, 30);
  return new Date(base + Number(serial) * 86400000);
}

function addDays(date, days) {
  const next = new Date(date);
  next.setDate(next.getDate() + days);
  return next;
}

function toDateInputValue(date) {
  return [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, "0"),
    String(date.getDate()).padStart(2, "0"),
  ].join("-");
}

function formatDisplayDate(date) {
  return `${toDateInputValue(date)} (${excelSerialDate(date)})`;
}

function formatCompactDate(date) {
  return toDateInputValue(date).replaceAll("-", "");
}

function normalizeContent(value) {
  const lines = String(value ?? "")
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);

  if (lines.length > 1 && /^\d{4,}$/.test(lines[lines.length - 1])) {
    lines.pop();
  }

  return lines.join(" ").replace(/\s+/g, " ").trim();
}

function cleanNumber(value) {
  if (value === null || value === undefined || value === "") return "";
  const text = String(value).replace(/,/g, "").trim();
  const number = Number(text);
  if (Number.isFinite(number)) return String(Math.round(number));
  return text;
}

function cleanInteger(value) {
  const text = String(value ?? "").replace(/,/g, "").trim();
  if (!text) return "";
  const number = Number(text);
  if (!Number.isFinite(number) || number < 0) return "";
  return String(Math.round(number));
}

function formatDailyReportDate(date) {
  return `${excelSerialDate(date)} (${toDateInputValue(date)})`;
}

function toCsv(rows) {
  return rows.map((row) => row.map(csvCell).join(",")).join("\r\n");
}

function downloadCsv(csv, filename) {
  const blob = new Blob(["\ufeff", csv], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

function csvCell(value) {
  const text = String(value ?? "");
  if (/[",\r\n]/.test(text)) return `"${text.replace(/"/g, '""')}"`;
  return text;
}

function countAlwaysBlankColumns() {
  const filled = new Set([
    "Owner",
    "Channel",
    "Campaign",
    "Content",
    "LaunchDate",
    "ReportDate",
    "ViewsPer24Hours",
    "ViewsPer48Hours",
    "ViewsPer7Days",
    "EngagementsPer24Hours",
    "EngagementsPer48Hours",
    "EngagementsPer7Days",
  ]);
  return TEMPLATE_HEADERS.filter((header) => !filled.has(header)).length;
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
