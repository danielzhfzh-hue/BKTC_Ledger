"use strict";

const state = {
  storePath: "", xlsxPath: "", xlsxExists: false, data: null, schema: null,
  tab: "摘要", _dirty: false,
  get dirty() { return this._dirty; },
  set dirty(value) {
    this._dirty = value;
    const button = document.getElementById("quickSave");
    button.disabled = !this.data;
    button.textContent = value ? "未保存 · 保存数据库" : "保存数据库";
    button.classList.toggle("pending-save", value);
  }, selection: new Set(), anchor: null,
  filter: "", colFilters: {}, sortBy: {}, rules: {}, jobFilter: null,
  customerFilter: null,
  version: "?", update: null, databaseInfo: null,
  operatorName: "", auditActions: new Set(), auditEvents: [], auditChain: null,
  quotations: [], currentQuotation: null, quoteDirty: false, quoteOptions: null,
  quotePaymentItems: [],
  columnWidths: (() => { try { return JSON.parse(localStorage.getItem("bktcLedgerColumnWidths") || "{}"); } catch (_) { return {}; } })(),
};

const ROW_H = 44, BUFFER = 20;

const GRID_WRAP_FIELDS = new Set(["订单内容", "设备型号", "付款条件", "说明", "备注"]);

function columnWidthKey(table, field) { return `${table}::${field}`; }
function defaultColumnWidth(table, field) {
  if (field === "客户") return 220;
  if (field === "JOB No") return 105;
  if (field === "担当者") return 105;
  if (GRID_WRAP_FIELDS.has(field)) return 220;
  if (["比例%", "账期天数", "总台数", "台数", "覆盖台数", "税率%"].includes(field)) return 92;
  if (["未税单价", "未税合计", "含税合计", "含税金额", "超期天数"].includes(field)) return 120;
  return 145;
}
function columnWidth(table, field) {
  const saved = Number(state.columnWidths?.[columnWidthKey(table, field)]);
  return Number.isFinite(saved) && saved > 0 ? saved : defaultColumnWidth(table, field);
}
function persistColumnWidths() {
  localStorage.setItem("bktcLedgerColumnWidths", JSON.stringify(state.columnWidths || {}));
}
function applyColumnWidth(table, field, width, save = true) {
  const key = columnWidthKey(table, field);
  state.columnWidths[key] = Math.max(68, Math.min(420, Math.round(width)));
  const col = [...document.querySelectorAll("#grid col[data-field]")]
    .find((node) => node.dataset.field === field);
  if (col) col.style.width = `${state.columnWidths[key]}px`;
  if (save) persistColumnWidths();
}
function autofitGridColumns(table = state.tab) {
  const fields = fieldsOf(table);
  for (const field of fields) {
    let max = field.name.length * 9 + 34;
    const sample = (state.data?.[table] || []).slice(0, 300);
    for (const rec of sample) {
      const text = s(rec[field.name]);
      max = Math.max(max, Math.min(48, text.length) * 8 + 28);
    }
    const min = field.name === "客户" ? 180 : (GRID_WRAP_FIELDS.has(field.name) ? 160 : 76);
    const cap = field.name === "客户" ? 360 : (GRID_WRAP_FIELDS.has(field.name) ? 340 : 260);
    state.columnWidths[columnWidthKey(table, field.name)] = Math.max(min, Math.min(cap, max));
  }
  persistColumnWidths();
  renderGrid();
}
function resetGridColumnWidths(table = state.tab) {
  for (const field of fieldsOf(table)) delete state.columnWidths[columnWidthKey(table, field.name)];
  persistColumnWidths();
  renderGrid();
}

const TAB_HINTS = {
  "合同订单": "本页 = 合同头信息。总台数、设备型号和付款条件文本自动汇总；修改 JOB No 会同步更新六表关联。",
  "付款条件": "点击“录入付款条件”后选择 JOB，一次维护完整付款条款；比例合计须 100%。客户自动带入，已被开票/回款引用的款类不可无关联地删除。",
  "设备台账": "设备型号和其他非自动字段可直接在表格修改；可从 Excel 复制多格数据后粘贴。日期输入 YYYYMMDD，或点日历选择；“录入设备”也可选择已有设备修改。",
  "发货批次": "点击“新增发货批次”填写批次并可勾选同一 JOB 的设备；台数、合计和覆盖番号自动计算。批次改名会同步关联表。",
  "开票记录": "点击“新增开票记录”；款类来自该 JOB 付款条件，覆盖范围只显示该 JOB 的批次/制造番号，覆盖台数和应收状态自动计算。",
  "回款记录": "点击“新增回款记录”；款类来自该 JOB 付款条件，可整批或逐台勾选，批次自动回写，覆盖台数和超期信息自动计算。",
};

const ENTRY_ACTION_LABELS = {
  "合同订单": "＋ 新建订单",
  "付款条件": "＋ 录入付款条件",
  "设备台账": "＋ 录入/修改设备",
  "发货批次": "＋ 新增发货批次",
  "开票记录": "＋ 新增开票记录",
  "回款记录": "＋ 新增回款记录",
};

const $ = (id) => document.getElementById(id);
function s(v) { return v === null || v === undefined ? "" : String(v); }

function parseDateInput(raw) {
  const text = s(raw).trim();
  if (!text) return { ok: true, value: "" };
  let match = text.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (!match) match = text.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$/);
  if (!match) return { ok: false, value: "" };
  const year = Number(match[1]), month = Number(match[2]), day = Number(match[3]);
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const monthDays = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  if (year < 1 || month < 1 || month > 12 || day < 1 || day > monthDays[month - 1]) {
    return { ok: false, value: "" };
  }
  return { ok: true, value: `${match[1]}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}` };
}

function compactDate(value) { return s(value).slice(0, 10).replace(/-/g, ""); }

function setDateInputValue(input, raw) {
  const node = typeof input === "string" ? $(input) : input;
  if (!node) return;
  const parsed = parseDateInput(raw);
  node.value = parsed.ok ? parsed.value : "";
  const proxy = node.closest(".date-entry")?.querySelector(".date-entry-text");
  if (proxy) {
    proxy.value = compactDate(node.value);
    proxy.dataset.lastValid = node.value;
    proxy.removeAttribute("aria-invalid");
  }
}

let activeDatePicker = null;

function closeDatePicker(restoreFocus = false) {
  if (!activeDatePicker) return;
  const { popup, trigger } = activeDatePicker;
  activeDatePicker = null;
  popup.remove();
  trigger.setAttribute("aria-expanded", "false");
  if (restoreFocus && trigger.isConnected) trigger.focus({ preventScroll: true });
}

document.addEventListener("pointerdown", (event) => {
  if (activeDatePicker && !activeDatePicker.popup.contains(event.target) &&
      !activeDatePicker.trigger.contains(event.target)) closeDatePicker();
}, true);
document.addEventListener("keydown", (event) => {
  if (activeDatePicker && event.key === "Escape") {
    event.preventDefault();
    event.stopImmediatePropagation();
    closeDatePicker(true);
  }
}, true);
document.addEventListener("scroll", (event) => {
  if (activeDatePicker && !activeDatePicker.popup.contains(event.target)) closeDatePicker();
}, true);
window.addEventListener("resize", () => closeDatePicker());

function openDatePicker(native, trigger) {
  if (native.disabled || native.readOnly) return;
  const wasOpen = activeDatePicker?.trigger === trigger;
  closeDatePicker();
  if (wasOpen) return;

  const selected = native.value;
  const now = new Date();
  const today = [now.getFullYear(), now.getMonth() + 1, now.getDate()]
    .map((part, i) => String(part).padStart(i ? 2 : 4, "0")).join("-");
  const [year, month] = (selected || today).split("-").map(Number);
  const popup = document.createElement("div");
  popup.className = "date-calendar";
  popup.setAttribute("role", "dialog");
  popup.setAttribute("aria-label", "选择日期");
  activeDatePicker = { popup, trigger };
  trigger.setAttribute("aria-expanded", "true");
  document.body.append(popup);

  function draw(currentYear, currentMonth, focusMove = 0) {
    const first = new Date(0);
    first.setFullYear(currentYear, currentMonth - 1, 1);
    const end = new Date(first);
    end.setMonth(end.getMonth() + 1, 0);
    const prefix = String(currentYear).padStart(4, "0") + "-" + String(currentMonth).padStart(2, "0") + "-";
    const weekdays = [..."一二三四五六日"].map((day) => "<span>" + day + "</span>").join("");
    let days = "<span></span>".repeat((first.getDay() + 6) % 7);
    for (let day = 1; day <= end.getDate(); day++) {
      const value = prefix + String(day).padStart(2, "0");
      days += `<button type="button" data-date="${value}" aria-pressed="${value === selected}" ${value === today ? 'aria-current="date"' : ""}>${day}</button>`;
    }
    popup.innerHTML = `<div class="date-calendar-head">
      <button type="button" data-month="-1" aria-label="上个月" ${currentYear === 1 && currentMonth === 1 ? "disabled" : ""}>‹</button>
      <b aria-live="polite">${currentYear} 年 ${currentMonth} 月</b>
      <button type="button" data-month="1" aria-label="下个月" ${currentYear === 9999 && currentMonth === 12 ? "disabled" : ""}>›</button>
    </div><div class="date-calendar-days">${weekdays}${days}</div>
    <button type="button" class="date-calendar-today" data-date="${today}">今天</button>`;
    const rect = trigger.getBoundingClientRect();
    popup.style.left = Math.max(8, Math.min(rect.right - popup.offsetWidth, innerWidth - popup.offsetWidth - 8)) + "px";
    const below = rect.bottom + 6;
    const above = rect.top - popup.offsetHeight - 6;
    const preferredTop = below + popup.offsetHeight <= innerHeight ? below : above;
    popup.style.top = Math.max(8, Math.min(preferredTop, innerHeight - popup.offsetHeight - 8)) + "px";
    const focus = focusMove ? popup.querySelector(`[data-month="${focusMove}"]:not(:disabled)`) :
      popup.querySelector('[aria-pressed="true"], [aria-current="date"]');
    (focus || popup.querySelector(".date-calendar-days button"))?.focus({ preventScroll: true });
    popup.onclick = (event) => {
      const button = event.target.closest("button");
      if (!button) return;
      if (!native.isConnected || !trigger.isConnected) return closeDatePicker();
      if (button.dataset.date) {
        const changed = native.value !== button.dataset.date;
        native.value = button.dataset.date;
        closeDatePicker(true);
        if (changed) {
          native.dispatchEvent(new Event("input", { bubbles: true }));
          native.dispatchEvent(new Event("change", { bubbles: true }));
        }
      } else if (button.dataset.month) {
        const move = Number(button.dataset.month);
        const next = new Date(first);
        next.setMonth(next.getMonth() + move);
        draw(next.getFullYear(), next.getMonth() + 1, move);
      }
    };
  }
  draw(year, month);
}

function enhanceDateInput(native) {
  if (!(native instanceof HTMLInputElement) || native.type !== "date" || native.dataset.dateEnhanced) return;
  native.dataset.dateEnhanced = "true";
  const wrapper = document.createElement("span");
  wrapper.className = "date-entry";
  const text = document.createElement("input");
  text.type = "text";
  text.className = "date-entry-text";
  text.inputMode = "numeric";
  text.autocomplete = "off";
  text.spellcheck = false;
  text.placeholder = "YYYYMMDD";
  text.title = "输入 YYYYMMDD 或日期格式；也可点日历选择";
  text.value = compactDate(native.value);
  text.dataset.lastValid = native.value;
  const picker = document.createElement("button");
  picker.type = "button";
  picker.className = "date-entry-button";
  picker.textContent = "▦";
  picker.title = "选择日期";
  picker.setAttribute("aria-label", "选择日期");
  const parent = native.parentNode;
  parent.insertBefore(wrapper, native);
  wrapper.append(text, picker, native);
  native.classList.add("date-picker-native");
  native.tabIndex = -1;
  native.setAttribute("aria-hidden", "true");

  text.addEventListener("input", () => {
    const parsed = parseDateInput(text.value);
    if (!parsed.ok) {
      text.setAttribute("aria-invalid", "true");
      return;
    }
    text.removeAttribute("aria-invalid");
    if (native.value !== parsed.value) {
      native.value = parsed.value;
      text.dataset.lastValid = parsed.value;
      native.dispatchEvent(new Event("input", { bubbles: true }));
    }
  });
  text.addEventListener("change", () => {
    const parsed = parseDateInput(text.value);
    if (!parsed.ok) {
      text.value = compactDate(native.value);
      text.removeAttribute("aria-invalid");
      toast("日期格式无效，请输入 YYYYMMDD 或使用日历选择。", "error");
      return;
    }
    native.value = parsed.value;
    text.value = compactDate(parsed.value);
    text.dataset.lastValid = parsed.value;
    text.removeAttribute("aria-invalid");
  });
  const syncProxy = () => {
    text.value = compactDate(native.value);
    text.dataset.lastValid = native.value;
    text.removeAttribute("aria-invalid");
  };
  native.addEventListener("input", syncProxy);
  native.addEventListener("change", syncProxy);
  picker.setAttribute("aria-haspopup", "dialog");
  picker.setAttribute("aria-expanded", "false");
  picker.addEventListener("click", () => openDatePicker(native, picker));
}

function enhanceDateInputs(root = document) {
  if (root.matches?.('input[type="date"]')) enhanceDateInput(root);
  root.querySelectorAll?.('input[type="date"]').forEach(enhanceDateInput);
}

enhanceDateInputs();
const dateInputObserver = new MutationObserver((mutations) => {
  for (const mutation of mutations) {
    for (const node of mutation.addedNodes) {
      if (node.nodeType === Node.ELEMENT_NODE) enhanceDateInputs(node);
    }
  }
});
dateInputObserver.observe(document.body, { childList: true, subtree: true });

function coverageValues(value) {
  return s(value).split(/[;；\r\n]+/).map((x) => x.trim()).filter(Boolean);
}
function replaceCoverageValue(value, previous, next) {
  if (!previous || previous === next) return value;
  let changed = false;
  const items = coverageValues(value).map((item) => {
    const pieces = item.split(/([→⇒⟶➡➝])/);
    for (let i = 0; i < pieces.length; i += 2) {
      if (pieces[i] === previous) { pieces[i] = next; changed = true; }
    }
    return pieces.join("");
  });
  return changed ? items.join(";") : value;
}
let _localIdCounter = 0;
function newLocalId() {
  _localIdCounter += 1;
  return `local-${Date.now()}-${_localIdCounter}`;
}

function markAuditAction(action) {
  if (action) state.auditActions.add(String(action));
  window.invalidateErpWorkspace?.();
}

function pendingAuditContext(source = "manual_save") {
  return { source, actions: [...state.auditActions] };
}

function clearPendingAuditActions() {
  state.auditActions.clear();
}

function esc(x) {
  return String(x ?? "").replace(/[&<>"']/g, (c) => (
    { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function toast(msg, kind = "") {
  const t = $("toast");
  t.textContent = msg;
  t.className = "toast " + kind;
  clearTimeout(t._h);
  t._h = setTimeout(() => t.classList.add("hidden"), 2600);
}

function setStatus(msg, kind = "") {
  const s = $("status");
  s.textContent = msg;
  s.className = "status" + (kind ? " " + kind : "");
}

function fieldsOf(table) {
  return state.schema[table].map((f) => ({
    name: f[0], type: f[1], options: f[2] || [], derived: !!f[3],
  }));
}
function val(rec, field) {
  const v = rec[field];
  return v === null || v === undefined ? "" : v;
}

function renderAll() {
  const setBadge = (id, ok, yes, no) => {
    const b = $(id); b.textContent = ok ? yes : no; b.className = ok ? "ok" : "no";
  };
  setBadge("badgeStore", !!state.storePath, "已连接", "未连接");
  setBadge("badgeXlsx", state.xlsxExists, "已生成", "未生成");
  const sidebarStore = $("erpSidebarStore");
  if (sidebarStore) sidebarStore.textContent = state.storePath ? "本地数据库 · 已连接" : "数据库未连接";
  const storeDot = document.querySelector(".erp-demo-dot");
  if (storeDot) {
    storeDot.classList.toggle("connected", !!state.storePath);
    storeDot.classList.toggle("disconnected", !state.storePath);
  }
  const operatorName = String(state.operatorName || "当前操作人").trim() || "当前操作人";
  if ($("erpSidebarOperator")) $("erpSidebarOperator").textContent = operatorName;
  if ($("erpAvatar")) {
    const parts = operatorName.split(/\s+/);
    $("erpAvatar").textContent = (parts.length > 1 ? parts[0][0] + parts[parts.length - 1][0] : operatorName.slice(0, 2)).toUpperCase();
  }
  $("setStore").textContent = state.storePath || "（未选择）";
  $("setXlsx").textContent = state.xlsxPath || "（由数据库自动确定）";
  if (document.activeElement !== $("setOperatorName")) {
    $("setOperatorName").value = state.operatorName || "";
  }
  $("setVersion").textContent = "v" + state.version;
  const db = state.databaseInfo || {};
  $("setRevision").textContent = db.revision ?? "—";
  $("setIntegrity").textContent = db.integrity === "ok" ? "正常" : (db.integrity || "—");
  $("setLastSaved").textContent = db.last_saved_at ? db.last_saved_at.replace("T", " ") : "—";
  renderSummary();
  renderGrid();
  renderCounts();
}

function currentContext() {
  // 从当前表的单值列筛选推导"新建行的上下文"（替代旧的客户/JOB 下拉）
  const cf = state.colFilters[state.tab] || {};
  const ctx = { job: "", customer: "" };
  if (state.jobFilter && state.jobFilter.size === 1) ctx.job = [...state.jobFilter][0];
  if (state.customerFilter && state.customerFilter.size === 1) {
    ctx.customer = [...state.customerFilter][0];
  }
  return ctx;
}

function renderSummary() {
  const cards = $("summaryCards");
  cards.innerHTML = "";
  if (!state.data) return;
  const counts = {};
  for (const t of Object.keys(state.schema)) counts[t] = state.data[t].length;
  const issues = validateAll();
  const errs = issues.filter((i) => i.severity === "error").length;
  const warns = issues.filter((i) => i.severity === "warning").length;
  const cardsHtml = [
    ["合同订单", counts["合同订单"]], ["付款条件", counts["付款条件"]],
    ["设备台账", counts["设备台账"]], ["发货批次", counts["发货批次"]],
    ["开票记录", counts["开票记录"]], ["回款记录", counts["回款记录"]],
    ["错误", errs], ["警告", warns],
  ].map(([k, v]) => {
    const jump = state.schema[k] ? ` data-jump="${esc(k)}"` : "";
    const cls = k === "错误" && v ? " alert" : (k === "警告" && v ? " warn" : "");
    return `<div class="card${cls}"${jump}><div class="k">${k}</div><div class="v">${v}</div></div>`;
  }).join("");
  cards.innerHTML = cardsHtml;
  const ul = $("summaryIssues");
  ul.innerHTML = issues.slice(0, 200).map((i) =>
    `<li class="${i.severity}">${esc(i.msg)}</li>`).join("") ||
    '<li class="info">无问题</li>';
}

function renderCounts() {
  if (!state.data) return;
  const parts = [];
  for (const t of Object.keys(state.schema)) parts.push(`${t} ${state.data[t].length}`);
  const revision = state.databaseInfo?.revision;
  $("counts").textContent = parts.join(" ｜ ") +
    (revision !== undefined ? ` ｜ DB r${revision}` : "") +
    (state.dirty ? " ｜ ● 订单未保存" : "") +
    (state.quoteDirty ? " ｜ ● 报价未保存" : "");
  const saveState = $("saveState");
  if (saveState) {
    saveState.classList.toggle("dirty", state.dirty);
    saveState.classList.toggle("saved", !state.dirty);
    saveState.lastChild.textContent = state.dirty ? "有未保存更改" : "已保存";
  }
}

function jobNoError(job) {
  if (!s(job).trim()) return "JOB No 不能为空";
  return /[\x00-\x1f\x7f-\x9f]/.test(job) ? "JOB No 不能包含控制字符" : "";
}

function validateAll() {
  const issues = [];
  if (!state.data) return issues;
  const jobs = new Set();
  for (const c of state.data["合同订单"]) {
    const job = s(c["JOB No"]).trim();
    const msg = jobNoError(job);
    if (msg) issues.push({ severity: "error", msg });
    if (jobs.has(job)) issues.push({ severity: "error", msg: `合同 JOB No 重复：${job}` });
    jobs.add(job);
  }
  for (const table of ["付款条件", "设备台账", "发货批次", "开票记录", "回款记录"]) {
    for (const rec of state.data[table]) {
      const job = String(rec["JOB No"] || "");
      if (!job) issues.push({ severity: "error", msg: `${table} 存在缺少 JOB No 的记录` });
      else if (!jobs.has(job)) issues.push({ severity: "error", msg: `${table} 引用了不存在的 JOB No：${job}` });
    }
  }
  for (const table of Object.keys(state.schema)) {
    for (const field of fieldsOf(table)) {
      if (field.type !== "select" || !field.options?.length) continue;
      const allowed = new Set(field.options);
      for (const rec of state.data[table]) {
        const value = s(rec[field.name]);
        if (value && !allowed.has(value)) {
          issues.push({ severity: "error", msg: `${table} ${field.name}值不在允许列表中：${value}` });
        }
      }
    }
  }
  const sums = Object.create(null);
  for (const t of state.data["付款条件"]) {
    if (!s(t["款类"])) continue; // 空占位行不参与比例校验
    sums[t["JOB No"]] = (sums[t["JOB No"]] || 0) + Number(t["比例%"] || 0);
  }
  for (const [job, total] of Object.entries(sums)) {
    if (Math.abs(total - 100) > 0.01) {
      issues.push({ severity: "error", msg: `${job} 付款条件比例合计 ${total}% ≠ 100%` });
    }
  }
  const termKinds = Object.create(null);
  for (const term of state.data["付款条件"]) {
    const job = s(term["JOB No"]), kind = s(term["款类"]);
    if (kind) (termKinds[job] ||= new Set()).add(kind);
  }
  for (const table of ["开票记录", "回款记录"]) {
    for (const rec of state.data[table]) {
      const job = s(rec["JOB No"]), kind = s(rec["款类"]);
      if (!kind || (table === "开票记录" && kind === "全额")) continue;
      if (!termKinds[job]?.has(kind)) {
        issues.push({ severity: "error", msg: `${table} ${job} 款类“${kind}”不在该 JOB 的付款条件中` });
      }
    }
  }
  const seen = new Set(), seenFull = new Set();
  for (const d of state.data["设备台账"]) {
    const job = String(d["JOB No"] || ""), ser = String(d["製造番号"] || ""), ki = String(d["機番"] || "");
    if (!ser) {
      issues.push({ severity: "warning", msg: `${job} 设备台账存在空製造番号（新建占位行待补）` });
      continue;
    }
    const k1 = job + "\u0001" + ser, k2 = k1 + "\u0001" + ki;
    if (seen.has(k1) && !(job === "23BS004" && (ser === "23BS004-058" || ser === "23BS004-061"))) {
      issues.push({ severity: "warning", msg: `製造番号重复：${job} ${ser}` });
    }
    seen.add(k1);
    if (seenFull.has(k2)) {
      issues.push({ severity: "error", msg: `设备业务键重复：${job} ${ser} ${ki}` });
    }
    seenFull.add(k2);
  }
  const shipmentKeys = new Set();
  for (const x of state.data["发货批次"]) {
    const key = s(x["JOB No"]) + "\u0001" + s(x["发货批次"]);
    if (!s(x["发货批次"])) issues.push({ severity: "error", msg: `${s(x["JOB No"])} 发货批次名称不能为空` });
    if (shipmentKeys.has(key)) issues.push({ severity: "error", msg: `发货批次业务键重复：${s(x["JOB No"])} ${s(x["发货批次"])}` });
    shipmentKeys.add(key);
  }
  const devBatches = new Set(state.data["设备台账"].map((d) => d["JOB No"] + "\u0001" + d["发货批次"]));
  for (const d of state.data["设备台账"]) {
    const batch = s(d["发货批次"]), key = s(d["JOB No"]) + "\u0001" + batch;
    if (batch && !shipmentKeys.has(key)) {
      issues.push({ severity: "error", msg: `${s(d["JOB No"])} 设备引用了不存在的发货批次：${batch}` });
    }
  }
  const deviceSerials = new Set(state.data["设备台账"]
    .filter((d) => s(d["製造番号"]))
    .map((d) => s(d["JOB No"]) + "\u0001" + s(d["製造番号"])));
  const jobsWithDevices = new Set(state.data["设备台账"].map((d) => s(d["JOB No"])));
  for (const table of ["开票记录", "回款记录"]) {
    for (const rec of state.data[table]) {
      const job = s(rec["JOB No"]);
      if (table === "回款记录") {
        const meaningful = s(rec["款类"]) || s(rec["回款日"])
          || ![null, undefined, "", 0].includes(rec["含税金额"]);
        if (meaningful && jobsWithDevices.has(job)
            && !s(rec["覆盖批次"]) && !s(rec["覆盖製造番号"])) {
          issues.push({ severity: "error", msg: `${job} 回款必须选择覆盖批次或设备，否则该笔金额不会参与未回收计算` });
        }
      }
      for (const batch of coverageValues(rec["覆盖批次"])) {
        if (!shipmentKeys.has(job + "\u0001" + batch)) {
          issues.push({ severity: "error", msg: `${table} ${job} 覆盖了不存在的批次：${batch}` });
        }
      }
      for (const serial of coverageValues(rec["覆盖製造番号"])) {
        if (!deviceSerials.has(job + "\u0001" + serial)) {
          issues.push({ severity: "error", msg: `${table} ${job} 覆盖了不存在的製造番号：${serial}` });
        }
      }
    }
  }
  for (const x of state.data["发货批次"]) {
    if (!devBatches.has(x["JOB No"] + "\u0001" + x["发货批次"])) {
      issues.push({ severity: "warning", msg: `${x["JOB No"]} 批次 ${x["发货批次"]} 无设备，生成后不会显示（请补设备或删除）` });
    }
  }
  for (const table of Object.keys(state.schema)) {
    const dateFields = fieldsOf(table).filter((f) => f.type === "date").map((f) => f.name);
    for (const rec of state.data[table]) {
      for (const field of dateFields) {
        const value = s(rec[field]);
        if (!value) continue;
        const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
        const dt = match ? new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3])) : null;
        if (!dt || dt.getFullYear() !== Number(match[1]) || dt.getMonth() !== Number(match[2]) - 1 || dt.getDate() !== Number(match[3])) {
          issues.push({ severity: "error", msg: `${s(rec["JOB No"])} ${field}=${value} 不是有效日期 YYYY-MM-DD` });
        }
      }
    }
  }
  return issues;
}

function switchTab(tab) {
  if (state.tab !== tab) {
    state.selection = new Set();
    state.anchor = null;
    closeColFilter();
  }
  state.tab = tab;
  $("panel-设置").classList.add("hidden");
  $("panel-跨表查询").classList.add("hidden");
  document.querySelectorAll(".tab").forEach((b) =>
    b.classList.toggle("active", b.dataset.tab === tab));
  $("panel-摘要").classList.toggle("hidden", tab !== "摘要");
  $("panel-表格").classList.toggle("hidden", ["摘要", "报价单", "使用指南", "预警规则", "审计记录"].includes(tab));
  $("panel-报价单").classList.toggle("hidden", tab !== "报价单");
  $("panel-使用指南").classList.toggle("hidden", tab !== "使用指南");
  $("panel-预警规则").classList.toggle("hidden", tab !== "预警规则");
  $("panel-审计记录").classList.toggle("hidden", tab !== "审计记录");
  document.querySelectorAll(".only-ship").forEach((b) =>
    b.classList.toggle("hidden", tab !== "发货批次"));
  const addButton = $("btnAddRecord");
  if (addButton && ENTRY_ACTION_LABELS[tab]) addButton.textContent = ENTRY_ACTION_LABELS[tab];
  if (tab === "审计记录") loadAuditEvents();
  if (tab === "报价单") loadQuotations($("quoteSearch").value.trim());
  if (state.schema?.[tab]) renderGrid();
  updateMoveInButton();
}

$("summaryCards").addEventListener("click", (e) => {
  const card = e.target.closest(".card[data-jump]");
  if (card) switchTab(card.dataset.jump);
});

function renderRules() {
  window.ResidualUI.renderLimits();
  const r = state.rules || {};
  $("rulesDays").value = r["临近天数"] ?? 30;
  $("rulesTol").value = r["金额容差"] ?? 0.01;
  $("rulesUnacc").checked = r["未验收待确认"] !== false;
  $("rulesInvBad").checked = r["发票异常待确认"] !== false;
}

function rulesFromForm() {
  return {
    ...state.rules,
    "尾差限额（分）": window.ResidualUI.readLimits(),
    "临近天数": Math.max(1, Math.round(Number($("rulesDays").value) || 30)),
    "金额容差": Math.max(0, Number($("rulesTol").value) || 0),
    "未验收待确认": $("rulesUnacc").checked,
    "发票异常待确认": $("rulesInvBad").checked,
  };
}

for (const id of ["rulesDays", "rulesTol", "rulesUnacc", "rulesInvBad", "tailLimits"]) {
  $(id).addEventListener("input", () => {
    state.rules = rulesFromForm();
    state.dirty = true;
    markAuditAction("warning_rule_edit");
    renderCounts();
  });
}

$("btnRulesDefault").addEventListener("click", () => {
  state.rules = { ...state.rules, "临近天数": 30, "金额容差": 0.01, "未验收待确认": true, "发票异常待确认": true };
  delete state.rules["尾差限额（分）"];
  renderRules();
  state.dirty = true;
  markAuditAction("warning_rule_reset");
  renderCounts();
});

const DEFAULT_TABLE_SORT = {
  "设备台账": ["JOB No", "签收日"],
  "发货批次": ["出荷日", "JOB No"],
  "开票记录": ["开票日", "JOB No"],
  "回款记录": ["回款日", "JOB No"],
};

function defaultTableSort(table) {
  const fields = DEFAULT_TABLE_SORT[table];
  return fields?.length ? { field: fields[0], dir: -1 } : null;
}

function compareDefaultTableRows(table, a, b) {
  for (const field of DEFAULT_TABLE_SORT[table] || []) {
    const left = s(a[field]), right = s(b[field]);
    if (!left && right) return 1;
    if (left && !right) return -1;
    const compared = right.localeCompare(left, "zh", { numeric: true });
    if (compared) return compared;
  }
  return s(b["记录ID"]).localeCompare(s(a["记录ID"]), "zh", { numeric: true });
}

function sortTableRows(table, rows) {
  if (!DEFAULT_TABLE_SORT[table]) return [...rows];
  return [...rows].sort((a, b) => compareDefaultTableRows(table, a, b));
}
window.sortTableRows = sortTableRows;

function visibleRows(table, excludedField = "") {
  const q = state.filter.trim().toLowerCase();
  const cf = state.colFilters[table] || {};
  const so = state.sortBy[table];
  const recs = state.data[table];
  const idxs = [];
  for (let i = 0; i < recs.length; i++) {
    const rec = recs[i];
    let keep = true;
    for (const f in cf) {
      if (f === "JOB No" || f === "客户") continue;
      if (f === excludedField) continue;
      const set = cf[f];
      if (set && !set.has(String(rec[f] ?? ""))) { keep = false; break; }
    }
    if (keep && excludedField !== "JOB No" && state.jobFilter
        && !state.jobFilter.has(String(rec["JOB No"] ?? ""))) keep = false;
    if (keep && excludedField !== "客户" && state.customerFilter
        && !state.customerFilter.has(String(rec["客户"] ?? ""))) keep = false;
    if (keep && q && !Object.values(rec).join(" ").toLowerCase().includes(q)) keep = false;
    if (keep) idxs.push(i);
  }
  if (so && so.dir) {
    const fld = fieldsOf(table).find((x) => x.name === so.field);
    const isNum = fld && (fld.type === "number" || fld.type === "int");
    const f = so.field, d = so.dir;
    idxs.sort((a, b) => {
      let cmp;
      if (isNum) cmp = (Number(recs[a][f]) || 0) - (Number(recs[b][f]) || 0);
      else cmp = String(recs[a][f] ?? "").localeCompare(String(recs[b][f] ?? ""), "zh");
      return d * cmp;
    });
  } else if (DEFAULT_TABLE_SORT[table]) {
    idxs.sort((a, b) => compareDefaultTableRows(table, recs[a], recs[b]));
  }
  return idxs;
}

function coverageContains(text, serial) {
  return coverageValues(text).some((item) =>
    item === serial || item.split(/[→⇒⟶➡➝]/).includes(serial));
}

function coverageMatches(record, device) {
  const serialText = s(record["覆盖製造番号"]);
  const serial = s(device["製造番号"]);
  const batch = s(device["发货批次"]);
  const batches = new Set(coverageValues(record["覆盖批次"]));
  if (serialText && serial) return coverageContains(serialText, serial) && (!batches.size || batches.has(batch));
  return batches.size > 0 && batches.has(batch);
}

function matchingCoverageRecords(records, device) {
  return records.filter((r) => coverageMatches(r, device));
}

function isoDateValue(value) {
  const m = s(value).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const ms = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const dt = new Date(ms);
  if (dt.getUTCFullYear() !== Number(m[1]) || dt.getUTCMonth() !== Number(m[2]) - 1 || dt.getUTCDate() !== Number(m[3])) return null;
  return ms;
}

function isoFromMs(ms) {
  const dt = new Date(ms);
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, "0")}-${String(dt.getUTCDate()).padStart(2, "0")}`;
}

function warrantyTermSettings(kind, term) {
  const days = term && Number.isFinite(Number(term["账期天数"]))
    ? Math.max(0, Math.trunc(Number(term["账期天数"]))) : 0;
  if (s(kind) !== "质保款") return { usesWarranty: false, days };
  const trigger = term ? s(term["触发条件"]) : "";
  if (term && trigger && trigger !== "质保期满后") return { usesWarranty: false, days };
  return { usesWarranty: true, days };
}

function warrantyEndInfo(record, jobDevices) {
  const covered = jobDevices.filter((dev) =>
    s(dev["是否无偿"]) !== "是" && coverageMatches(record, dev));
  if (!covered.length) return { end: null, missing: true };
  const ends = [];
  let missing = false;
  for (const dev of covered) {
    const end = isoDateValue(dev["质保结束日"]);
    if (end === null) missing = true;
    else ends.push(end);
  }
  return { end: ends.length ? Math.max(...ends) : null, missing };
}

function warrantyDueDate(kind, term, warrantyEnd) {
  const settings = warrantyTermSettings(kind, term);
  return settings.usesWarranty && warrantyEnd !== null
    ? warrantyEnd + settings.days * 86400000 : null;
}

function recomputeDerived() {
  // 镜像 core.derive()：前端即时显示，保存时后端再权威计算。
  const d = state.data;
  if (!d) return;
  const customerByJob = Object.create(null);
  for (const c of d["合同订单"]) customerByJob[s(c["JOB No"])] = s(c["客户"]);
  for (const table of ["付款条件", "设备台账", "发货批次", "开票记录", "回款记录"]) {
    for (const rec of d[table]) rec["客户"] = customerByJob[s(rec["JOB No"])] || "";
  }

  const devBy = {}, devicesByJob = Object.create(null);
  for (const dev of d["设备台账"]) {
    const job = s(dev["JOB No"]);
    (devBy[job + "\u0001" + s(dev["发货批次"])] ||= []).push(dev);
    (devicesByJob[job] ||= []).push(dev);
  }
  for (const x of d["发货批次"]) {
    const devs = devBy[s(x["JOB No"]) + "\u0001" + s(x["发货批次"])] || [];
    x["台数"] = devs.length;
    x["未税合计"] = Math.round(devs.reduce((a, v) => a + (Number(v["未税单价"]) || 0), 0) * 1000) / 1000;
    x["含税合计"] = Math.round(x["未税合计"] * 1.13 * 100) / 100;
    x["覆盖製造番号"] = devs.map((v) => s(v["製造番号"])).filter(Boolean).join(";");
  }

  const cnt = Object.create(null), models = Object.create(null), termsByJob = Object.create(null);
  for (const t of d["付款条件"]) (termsByJob[s(t["JOB No"])] ||= []).push(t);
  for (const dev of d["设备台账"]) {
    const job = s(dev["JOB No"]);
    cnt[job] = (cnt[job] || 0) + 1;
    (models[job] ||= new Set()).add(s(dev["设备型号"]));
    dev["验收状态"] = s(dev["质保开始日"]) ? "已验收" : "未验收";
  }
  for (const c of d["合同订单"]) {
    const job = s(c["JOB No"]);
    c["总台数"] = cnt[job] || 0;
    if (!s(c["设备型号"])) c["设备型号"] = [...(models[job] || new Set())].filter(Boolean).sort().join(";");
    const desc = (termsByJob[job] || []).map((t) => s(t["说明"]).trim()).filter(Boolean).join("；");
    if (desc) c["付款条件"] = desc;
  }

  for (const table of ["开票记录", "回款记录"]) {
    for (const rec of d[table]) {
      const serials = new Set(coverageValues(rec["覆盖製造番号"]));
      const jobDevices = devicesByJob[s(rec["JOB No"])] || [];
      const hasCoverage = serials.size || coverageValues(rec["覆盖批次"]).length;
      rec["覆盖台数"] = hasCoverage
        ? jobDevices.filter((dev) => coverageMatches(rec, dev)).length
        : 0;
      if (serials.size) {
        const batches = [];
        let safeToRebuild = true;
        for (const token of serials) {
          const parts = new Set(token.split(/[→⇒⟶➡➝]/).filter(Boolean));
          const matches = jobDevices.filter((dev) =>
            s(dev["製造番号"]) === token || parts.has(s(dev["製造番号"])));
          if (matches.length !== 1) { safeToRebuild = false; break; }
          const batch = s(matches[0]["发货批次"]);
          if (batch && !batches.includes(batch)) batches.push(batch);
        }
        const blankSerialBatches = new Set(jobDevices
          .filter((dev) => !s(dev["製造番号"]))
          .map((dev) => s(dev["发货批次"])));
        const removesBlankSerialBatch = coverageValues(rec["覆盖批次"])
          .some((batch) => !batches.includes(batch) && blankSerialBatches.has(batch));
        if (removesBlankSerialBatch) safeToRebuild = false;
        if (safeToRebuild && batches.length) rec["覆盖批次"] = batches.join(";");
      }
      if (table === "开票记录") {
        const opened = isoDateValue(rec["开票日"]);
        const term = (state.data["付款条件"] || []).find((t) => s(t["JOB No"]) === s(rec["JOB No"]) && s(t["款类"]) === s(rec["款类"]));
        const days = rec["账期天数"] == null || rec["账期天数"] === "" ? term?.["账期天数"] : rec["账期天数"];
        let base = opened;
        if (opened !== null && s(term?.["触发条件"]) === "月结次月月底") {
          const date = new Date(opened);
          base = Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + 2, 0);
        }
        rec["应收回款日"] = opened === null ? ""
          : !term && (days == null || days === "") ? "" : isoFromMs(base + (parseInt(days, 10) || 0) * 86400000);
      }
    }
  }

  const invoicesByJob = Object.create(null), paymentsByJob = Object.create(null);
  for (const inv of d["开票记录"]) (invoicesByJob[s(inv["JOB No"])] ||= []).push(inv);
  for (const pay of d["回款记录"]) (paymentsByJob[s(pay["JOB No"])] ||= []).push(pay);
  const coveredDevices = (rec, jobDevices) => jobDevices.filter((dev) =>
    s(dev["是否无偿"]) !== "是" && coverageMatches(rec, dev));
  const allocatedAmount = (rec, selectedDevices, jobDevices) => {
    const covered = coveredDevices(rec, jobDevices);
    const coveredSet = new Set(covered);
    const total = covered.reduce((sum, dev) => sum + (Number(dev["未税单价"]) || 0), 0);
    const selected = selectedDevices.reduce((sum, dev) =>
      sum + (coveredSet.has(dev) ? (Number(dev["未税单价"]) || 0) : 0), 0);
    return total ? (Number(rec["含税金额"]) || 0) * selected / total : 0;
  };
  const today = Date.UTC(new Date().getFullYear(), new Date().getMonth(), new Date().getDate());
  for (const inv of d["开票记录"]) {
    const meaningful = s(inv["款类"]) || s(inv["开票日"]) || Number(inv["含税金额"]) || s(inv["覆盖批次"]) || s(inv["覆盖製造番号"]);
    if (!meaningful) { inv["回款状态"] = ""; continue; }
    const job = s(inv["JOB No"]), kind = s(inv["款类"]), jobDevices = devicesByJob[job] || [];
    const term = (termsByJob[job] || []).find((x) => s(x["款类"]) === kind);
    const warranty = warrantyTermSettings(kind, term);
    const trigger = s(term?.["触发条件"]);
    if (["验收后", "验收合格后", "货到签收后", "合同生效后"].includes(trigger)) {
      const field = trigger === "货到签收后" ? "签收日" : "质保开始日";
      const dates = trigger === "合同生效后"
        ? [isoDateValue((d["合同订单"] || []).find((order) => s(order["JOB No"]) === job)?.["合同生效日"])]
        : coveredDevices(inv, jobDevices).map((dev) => isoDateValue(dev[field]));
      const days = inv["账期天数"] == null || inv["账期天数"] === "" ? term["账期天数"] : inv["账期天数"];
      inv["应收回款日"] = dates.length && dates.every((date) => date !== null)
        ? isoFromMs(Math.max(...dates) + (Number(days) || 0) * 86400000) : "";
    } else if (warranty.usesWarranty) {
      const info = warrantyEndInfo(inv, jobDevices);
      const warrantyDue = info.missing ? null : warrantyDueDate(kind, term, info.end);
      inv["应收回款日"] = warrantyDue === null ? "" : isoFromMs(warrantyDue);
    }
    const candidates = (paymentsByJob[job] || []).filter((p) => kind === "全额" || s(p["款类"]) === kind);
    const relatedInvoices = (invoicesByJob[job] || []).filter((other) => s(other["款类"]) === kind);
    const invDevices = coveredDevices(inv, jobDevices);
    const paid = jobDevices.length
      ? candidates.reduce((sum, p) => sum + allocatedAmount(p, invDevices, jobDevices), 0)
      : candidates.reduce((sum, p) => sum + (Number(p["含税金额"]) || 0), 0);
    const invoiced = jobDevices.length
      ? relatedInvoices.reduce((sum, other) => sum + allocatedAmount(other, invDevices, jobDevices), 0)
      : relatedInvoices.reduce((sum, other) => sum + (Number(other["含税金额"]) || 0), 0);
    const amount = invoiced || Number(inv["含税金额"]) || 0;
    const due = isoDateValue(inv["应收回款日"]);
    inv["回款状态"] = amount > 0 && paid >= amount - 0.01 ? "已回款"
      : paid > 0.01 ? "部分回款" : due !== null && due < today ? "超期未回" : "未回款";
  }
  for (const pay of d["回款记录"]) {
    const job = s(pay["JOB No"]), kind = s(pay["款类"]), jobDevices = devicesByJob[job] || [];
    const term = (termsByJob[job] || []).find((x) => s(x["款类"]) === kind);
    const warranty = warrantyTermSettings(kind, term);
    const candidates = (invoicesByJob[job] || []).filter((inv) => [kind, "全额"].includes(s(inv["款类"])));
    let relevant = candidates;
    if (jobDevices.length) {
      relevant = [];
      for (const dev of coveredDevices(pay, jobDevices)) {
        for (const inv of matchingCoverageRecords(candidates, dev)) if (!relevant.includes(inv)) relevant.push(inv);
      }
    }
    let due;
    if (warranty.usesWarranty) {
      const info = warrantyEndInfo(pay, jobDevices);
      const warrantyDue = info.missing ? null : warrantyDueDate(kind, term, info.end);
      due = warrantyDue;
    } else {
      const dues = relevant.map((inv) => isoDateValue(inv["应收回款日"])).filter((v) => v !== null);
      due = dues.length ? Math.min(...dues) : null;
    }
    pay["对应应收回款日"] = due === null ? "" : isoFromMs(due);
    const paidOn = isoDateValue(pay["回款日"]);
    if (due !== null && paidOn !== null) {
      const days = Math.max(0, Math.round((paidOn - due) / 86400000));
      pay["是否超期"] = days ? "是" : "否";
      pay["超期天数"] = days;
    } else {
      pay["是否超期"] = "";
      pay["超期天数"] = null;
    }
  }
}

function selectedRowIndexes(table = state.tab) {
  if (!state.data?.[table]) return [];
  return visibleRows(table).filter((ri) => state.selection.has(state.data[table][ri]["记录ID"]));
}

function renderGrid() {
  const table = state.tab;
  if (!state.schema?.[table] || !state.data) return;
  const fields = fieldsOf(table);
  const all = visibleRows(table);
  const visibleIds = new Set(all.map((ri) => state.data[table][ri]["记录ID"]));
  state.selection = new Set([...state.selection].filter((id) => visibleIds.has(id)));
  if (!visibleIds.has(state.anchor)) state.anchor = null;
  const total = all.length;
  const so = state.sortBy[state.tab] || defaultTableSort(state.tab);
  const cfT = state.colFilters[state.tab] || {};
  const colgroup = `<col data-field="__check" style="width:36px">` + fields.map((f) =>
    `<col data-field="${esc(f.name)}" style="width:${columnWidth(table, f.name)}px">`
  ).join("");
  let cg = $("grid").querySelector("colgroup");
  if (!cg) {
    cg = document.createElement("colgroup");
    $("grid").insertBefore(cg, $("grid").firstChild);
  }
  cg.innerHTML = colgroup;
  const head = `<tr><th class="cb"></th>` +
    fields.map((f) => {
      const ind = (so && so.field === f.name) ? (so.dir === 1 ? "▲" : "▼") : "";
      const activeFilter = f.name === "JOB No" ? state.jobFilter
        : (f.name === "客户" ? state.customerFilter : cfT[f.name]);
      const act = activeFilter ? " filt-on" : "";
      return `<th class="col-h${act}" data-field="${esc(f.name)}" title="${esc(f.name)}（点击排序）">` +
        `<span class="col-h-name">${esc(f.name)}${f.derived ? " (自动)" : ""}</span>` +
        `<span class="sort-ind">${ind}</span>` +
        `<span class="col-filt" data-field="${esc(f.name)}" title="筛选">▾</span>` +
        `<span class="col-resize-handle" data-resize-field="${esc(f.name)}" title="拖动调整列宽"></span></th>`;
    }).join("") + "</tr>";
  const wrap = $("gridWrap");
  const viewH = wrap.clientHeight || 600;
  const scrollTop = wrap.scrollTop || 0;
  let start = 0, end = total;
  if (total > 300) {
    start = Math.max(0, Math.floor(scrollTop / ROW_H) - BUFFER);
    end = Math.min(total, start + Math.ceil(viewH / ROW_H) + BUFFER * 2);
  }
  const rows = all.slice(start, end);
  const ncol = fields.length + 1;
  let html = `<tr class="spacer" style="height:${start * ROW_H}px"><td colspan="${ncol}"></td></tr>`;
  html += rows.map((ri) => {
    const rec = state.data[table][ri];
    const sel = state.selection.has(rec["记录ID"]) ? " selected" : "";
    const warn = table === "发货批次" && !Number(rec["台数"] || 0) ? " warn-row" : "";
    const cells = fields.map((f) => {
      const v = val(rec, f.name);
      const wrapClass = GRID_WRAP_FIELDS.has(f.name) ? " grid-wrap-cell" : " grid-nowrap-cell";
      if (f.derived) {
        return `<td class="auto${wrapClass}" title="自动计算"><span>${esc(v)}</span></td>`;
      }
      if (["开票记录", "回款记录"].includes(table)
          && ["覆盖批次", "覆盖製造番号"].includes(f.name)) {
        const values = coverageValues(v);
        const label = f.name === "覆盖批次"
          ? (values.length ? values.join("、") : "选择批次")
          : (values.length ? `${values.length} 台设备` : "勾选设备");
        const pickerTitle = f.name === "覆盖批次" ? "按批次选择并带入整批设备" : "按单台设备逐一勾选";
        return `<td class="coverage-cell"><button type="button" class="coverage-picker" data-coverage-field="${esc(f.name)}" title="${pickerTitle}">${esc(label)} <span>▾</span></button></td>`;
      }
      if (f.type === "select") {
        let options = f.options;
        if (["开票记录", "回款记录"].includes(table) && f.name === "款类") {
          options = paymentKindsForJob(s(rec["JOB No"]));
          if (s(v) && !options.includes(s(v))) options = [...options, s(v)];
        }
        const opts = ["", ...options].map((o) =>
          `<option value="${esc(o)}" ${String(v) === String(o) ? "selected" : ""}>${esc(o || "（空）")}</option>`).join("");
        return `<td><select data-f="${esc(f.name)}">${opts}</select></td>`;
      }
      if (f.type === "date") {
        if (v === "") {
          return `<td class="date-cell empty" data-datefield="${esc(f.name)}"><span class="date-ph" title="点击设置日期">—</span></td>`;
        }
        return `<td class="date-cell"><input type="date" data-f="${esc(f.name)}" value="${esc(v)}"></td>`;
      }
      if (f.type === "number" || f.type === "int") {
        return `<td><input type="number" step="any" data-f="${esc(f.name)}" value="${esc(v)}"></td>`;
      }
      if (GRID_WRAP_FIELDS.has(f.name)) {
        return `<td class="${wrapClass.trim()}"><textarea rows="2" data-f="${esc(f.name)}" title="${esc(v)}">${esc(v)}</textarea></td>`;
      }
      return `<td class="${wrapClass.trim()}" title="${esc(v)}"><input type="text" data-f="${esc(f.name)}" value="${esc(v)}"></td>`;
    }).join("");
    return `<tr data-ri="${ri}" class="${sel}${warn}">` +
      `<td class="cb"><input type="checkbox" ${sel ? "checked" : ""}></td>${cells}</tr>`;
  }).join("");
  html += `<tr class="spacer" style="height:${(total - end) * ROW_H}px"><td colspan="${ncol}"></td></tr>`;
  $("gridBody").innerHTML = html;
  $("gridHead").innerHTML = head;
  const hint = $("tabHint");
  let h = TAB_HINTS[table] || "";
  if (state.customerFilter) h += `　［跨表客户筛选：${[...state.customerFilter].map(esc).join("、")}］`;
  if (state.jobFilter) h += `　［跨表 JOB 筛选：${[...state.jobFilter].map(esc).join("、")}］`;
  hint.textContent = h;
  updateMoveInButton();
}

function applySelectionClasses() {
  document.querySelectorAll("#gridBody tr[data-ri]").forEach((tr) => {
    const ri = Number(tr.dataset.ri);
    const sel = state.selection.has(state.data[state.tab][ri]["记录ID"]);
    tr.classList.toggle("selected", sel);
    const cb = tr.querySelector("td.cb input");
    if (cb) cb.checked = sel;
  });
  updateMoveInButton();
}

let _moveInDefaults = null;

function updateMoveInButton() {
  const button = $("btnMoveInRequest");
  if (!button) return;
  const indexes = selectedRowIndexes();
  const valid = state.tab === "发货批次" && indexes.length === 1
    && !!state.data?.["发货批次"]?.[indexes[0]];
  button.disabled = !valid;
  button.title = valid
    ? "根据选中的发货批次生成搬入依頼書"
    : "请在发货批次页恰好选择一个批次";
}

function setMoveInErrors(messages) {
  const box = $("moveInErrors");
  const values = Array.isArray(messages) ? messages.filter(Boolean) : [String(messages || "")];
  if (!values.length) {
    box.classList.add("hidden");
    box.innerHTML = "";
    return;
  }
  box.classList.remove("hidden");
  box.innerHTML = values.map((message) => `<div>${esc(message)}</div>`).join("");
}

function renderMoveInDefaults(form) {
  $("moveInSource").textContent =
    `${form.job_no} · 发货批次 ${form.batch} · 出荷日 ${form.ship_date || "未填写"} · 共 ${form.devices.length} 台设备`;
  const rows = form.devices.map((device) => `
    <div class="move-in-device-row">
      <span>${esc(device.model || "—")}</span>
      <span>${esc(device.machine_no || "—")}</span>
      <span>${esc(device.serial_no || "—")}</span>
      <span>${esc(device.po_no || "—")}</span>
    </div>`).join("");
  $("moveInDevices").innerHTML = `
    <div class="move-in-device-row head"><span>機種</span><span>機番</span><span>制番</span><span>PO No</span></div>${rows}`;
  setDateInputValue("moveInIssueDate", form.issue_date);
  setDateInputValue("moveInDate", form.move_in_date);
  $("moveInTime").value = s(form.move_in_time);
  $("moveInPeriod").value = s(form.move_in_period);
  $("moveInContact").value = s(form.contact);
  $("moveInCustomer").value = s(form.customer);
  $("moveInAddress").value = s(form.address);
  $("moveInDepartment").value = s(form.department);
  $("moveInOtherDepartment").value = s(form.other_department);
  $("moveInCustomerId").value = form.has_customer_id ? "yes" : "no";
  $("moveInVehicleType").value = s(form.vehicle_type);
  $("moveInVehicleTonnage").value = s(form.vehicle_tonnage);
  $("moveInVehicleNote").value = s(form.vehicle_note);
  $("moveInNotes").value = s(form.notes);
  $("moveInSystemNotes").textContent = form.system_notes
    ? `系统自动带入：${String(form.system_notes).replace(/\n/g, "；")}`
    : "PO 将按原表格式写入特記事項。";
  $("moveInManager").value = s(form.manager);
  $("moveInIssuer").value = s(form.issuer);
}

function closeMoveInModal() {
  $("moveInModal").classList.add("hidden");
  _moveInDefaults = null;
  setMoveInErrors([]);
}

async function openMoveInRequest() {
  const indexes = selectedRowIndexes("发货批次");
  if (state.tab !== "发货批次" || indexes.length !== 1) {
    toast("请在发货批次页恰好选择一个批次", "error");
    return;
  }
  const shipmentId = state.data["发货批次"][indexes[0]]["记录ID"];
  if (state.dirty) {
    if (!confirm("当前有未保存更改。生成搬入依頼書前需要先保存数据库，是否保存并继续？")) return;
    if (!(await saveCurrent(false))) return;
  }
  const shipment = state.data["发货批次"].find((rec) => rec["记录ID"] === shipmentId);
  if (!shipment || !s(shipment["记录ID"])) {
    toast("所选批次缺少记录ID，请先保存数据库", "error");
    return;
  }
  try {
    setStatus("正在读取所选批次及关联设备…");
    _moveInDefaults = await call("get_move_in_request_defaults", s(shipment["记录ID"]));
    renderMoveInDefaults(_moveInDefaults);
    $("moveInModal").classList.remove("hidden");
    setStatus("已读取搬入依頼书基础信息，请补充搬入信息");
  } catch (err) {
    setStatus(String(err), "error");
    toast(String(err), "error");
  }
}

function readMoveInForm() {
  return {
    ..._moveInDefaults,
    issue_date: $("moveInIssueDate").value,
    move_in_date: $("moveInDate").value,
    move_in_time: $("moveInTime").value.trim(),
    move_in_period: $("moveInPeriod").value,
    contact: $("moveInContact").value.trim(),
    customer: $("moveInCustomer").value.trim(),
    address: $("moveInAddress").value.trim(),
    department: $("moveInDepartment").value.trim(),
    other_department: $("moveInOtherDepartment").value.trim(),
    has_customer_id: $("moveInCustomerId").value === "yes",
    vehicle_type: $("moveInVehicleType").value,
    vehicle_tonnage: $("moveInVehicleTonnage").value.trim(),
    vehicle_note: $("moveInVehicleNote").value.trim(),
    notes: $("moveInNotes").value,
    manager: $("moveInManager").value.trim(),
    issuer: $("moveInIssuer").value.trim(),
  };
}

$("btnMoveInRequest").addEventListener("click", openMoveInRequest);
$("moveInClose").addEventListener("click", closeMoveInModal);
$("moveInCancel").addEventListener("click", closeMoveInModal);
$("moveInModal").addEventListener("mousedown", (event) => {
  if (event.target === $("moveInModal")) closeMoveInModal();
});
$("moveInExport").addEventListener("click", async () => {
  if (!_moveInDefaults) return;
  const form = readMoveInForm();
  const errors = [];
  if (!form.customer) errors.push("搬入先名不能为空");
  if (!form.address) errors.push("搬入先地址不能为空");
  if (!form.move_in_date) errors.push("搬入日期不能为空");
  if (errors.length) { setMoveInErrors(errors); return; }
  setMoveInErrors([]);
  try {
    $("moveInExport").disabled = true;
    setStatus("正在生成搬入依頼書 XLSX…");
    const result = await call("export_move_in_request", form);
    closeMoveInModal();
    setStatus(`搬入依頼書已生成：${result.path}${result.notice ? `；${result.notice}` : ""}`);
    toast(result.notice || "搬入依頼書已生成", "ok");
    await call("open_path", result.path);
  } catch (err) {
    setMoveInErrors([String(err)]);
    setStatus(String(err), "error");
    toast(String(err), "error");
  } finally {
    $("moveInExport").disabled = false;
  }
});

function syncContractDeviceModels(job) {
  const contract = state.data["合同订单"].find((row) => s(row["JOB No"]) === s(job));
  if (!contract) return;
  const models = [...new Set(state.data["设备台账"]
    .filter((row) => s(row["JOB No"]) === s(job))
    .map((row) => s(row["设备型号"]).trim())
    .filter(Boolean))].sort();
  contract["设备型号"] = models.join(";");
}

function updateRec(table, ri, field, raw, deferRecompute = false) {
  const f = fieldsOf(table).find((x) => x.name === field);
  if (!f || f.derived) return;
  const rec = state.data[table][ri];
  const previous = s(rec[field]);
  let v = raw;
  if (f.type === "number") v = raw === "" ? null : Number(raw);
  else if (f.type === "int") v = raw === "" ? null : Math.round(Number(raw));
  else if (f.type === "date") {
    const parsed = parseDateInput(raw);
    if (!parsed.ok) {
      toast(`${field} 格式无效，请输入 YYYYMMDD 或使用日历选择。`, "error");
      return;
    }
    v = parsed.value;
  }
  rec[field] = v;
  if (table === "设备台账" && field === "设备型号" && previous !== s(v)) {
    syncContractDeviceModels(rec["JOB No"]);
  }
  if (table === "合同订单" && field === "JOB No" && previous !== s(v)) {
    for (const child of ["付款条件", "设备台账", "发货批次", "开票记录", "回款记录"]) {
      for (const row of state.data[child]) {
        if (s(row["JOB No"]) === previous) row["JOB No"] = v;
      }
    }
    if (state.jobFilter?.has(previous)) {
      state.jobFilter.delete(previous);
      state.jobFilter.add(s(v));
    }
  }
  if (table === "发货批次" && field === "发货批次" && previous !== s(v)) {
    const job = s(rec["JOB No"]), next = s(v);
    for (const device of state.data["设备台账"]) {
      if (s(device["JOB No"]) === job && s(device["发货批次"]) === previous) device["发货批次"] = next;
    }
    for (const child of ["开票记录", "回款记录"]) {
      for (const row of state.data[child]) {
        if (s(row["JOB No"]) !== job) continue;
        row["覆盖批次"] = replaceCoverageValue(row["覆盖批次"], previous, next);
      }
    }
  }
  if (table === "设备台账" && field === "製造番号" && previous !== s(v)) {
    const job = s(rec["JOB No"]), next = s(v);
    for (const child of ["开票记录", "回款记录"]) {
      for (const row of state.data[child]) {
        if (s(row["JOB No"]) === job) {
          row["覆盖製造番号"] = replaceCoverageValue(
            row["覆盖製造番号"], previous, next
          );
        }
      }
    }
  }
  if (table === "付款条件" && field === "款类" && previous !== s(v)) {
    const job = s(rec["JOB No"]), next = s(v);
    const oldKindStillExists = state.data["付款条件"].some((row) =>
      row !== rec && s(row["JOB No"]) === job && s(row["款类"]) === previous);
    if (!oldKindStillExists) {
      for (const child of ["开票记录", "回款记录"]) {
        for (const row of state.data[child]) {
          if (s(row["JOB No"]) === job && s(row["款类"]) === previous) row["款类"] = next;
        }
      }
    }
  }
  state.dirty = true;
  markAuditAction("grid_edit");
  if (!deferRecompute) {
    recomputeDerived();
    renderCounts();
  }
}

$("gridBody").addEventListener("input", (e) => {
  const tr = e.target.closest("tr");
  if (!tr) return;
  const ri = Number(tr.dataset.ri);
  updateRec(state.tab, ri, e.target.dataset.f, e.target.value);
});

$("gridBody").addEventListener("change", (e) => {
  if (e.target.type === "checkbox" && e.target.closest("td.cb")) {
    const tr = e.target.closest("tr");
    const ri = Number(tr.dataset.ri);
    const id = state.data[state.tab][ri]["记录ID"];
    state.anchor = id;
    if (e.target.checked) state.selection.add(id);
    else state.selection.delete(id);
    tr.classList.toggle("selected", e.target.checked);
    updateMoveInButton();
    return;
  }
  const tr = e.target.closest("tr");
  if (tr) {
    const ri = Number(tr.dataset.ri);
    updateRec(state.tab, ri, e.target.dataset.f, e.target.value);
    renderGrid();
    renderSummary();
  }
});

function selectRow(ri, extend) {
  const rows = visibleRows(state.tab);
  const b = rows.indexOf(ri);
  if (b < 0) return;
  const id = state.data[state.tab][ri]["记录ID"];
  const a = rows.findIndex((i) => state.data[state.tab][i]["记录ID"] === state.anchor);
  if (extend && a >= 0) {
    const [lo, hi] = a < b ? [a, b] : [b, a];
    state.selection = new Set(rows.slice(lo, hi + 1).map((i) => state.data[state.tab][i]["记录ID"]));
  } else {
    state.anchor = id;
    if (state.selection.has(id)) state.selection.delete(id);
    else state.selection.add(id);
  }
  applySelectionClasses();
}

$("gridWrap").addEventListener("scroll", () => {
  if (state.tab === "摘要" || state._raf) return;
  state._raf = requestAnimationFrame(() => { state._raf = null; renderGrid(); });
});

$("gridBody").addEventListener("mousedown", (e) => {
  if (e.target.closest("td.cb") || e.target.tagName === "INPUT" || e.target.tagName === "SELECT"
      || e.target.closest(".date-entry")
      || e.target.closest("td.date-cell.empty") || e.target.closest(".coverage-picker")) return;
  const tr = e.target.closest("tr");
  if (!tr) return;
  e.preventDefault();
  selectRow(Number(tr.dataset.ri), e.shiftKey || e.metaKey || e.ctrlKey);
});

// 空日期单元格：点击才挂日期选择器（macOS 原生 picker 会把空值显示成"今天"，造成"假数据"错觉）
$("gridBody").addEventListener("click", (e) => {
  const picker = e.target.closest(".coverage-picker");
  if (picker) {
    const tr = picker.closest("tr[data-ri]");
    if (tr) openCoverageModal(state.tab, Number(tr.dataset.ri), picker.dataset.coverageField);
    return;
  }
  const td = e.target.closest("td.date-cell.empty");
  if (!td) return;
  const field = td.dataset.datefield;
  td.classList.remove("empty");
  td.innerHTML = `<input type="date" data-f="${esc(field)}" value="">`;
  enhanceDateInputs(td);
  td.querySelector(".date-entry-text")?.focus();
});
$("gridBody").addEventListener("focusout", (e) => {
  const inp = e.target;
  const wrapper = inp.closest(".date-entry");
  if (wrapper && (wrapper.contains(e.relatedTarget) ||
      (activeDatePicker && wrapper.contains(activeDatePicker.trigger) && activeDatePicker.popup.contains(e.relatedTarget)))) return;
  const native = inp.type === "date" ? inp : wrapper?.querySelector("input[type=\"date\"]");
  if (native && native.value === "") {
    const td = native.closest("td.date-cell");
    if (td && !td.classList.contains("empty")) {
      td.classList.add("empty");
      td.innerHTML = `<span class="date-ph" title="点击设置日期">—</span>`;
    }
  }
});

document.querySelectorAll(".toolbar [data-act]").forEach((b) => {
  b.addEventListener("click", () => {
    const act = b.dataset.act;
    const table = state.tab;
    if (act === "add") {
      if (table === "合同订单") openNewOrder();
      else openEntryModal(table);
    } else if (act === "del") {
      const idxs = selectedRowIndexes(table).sort((a, b) => b - a);
      if (!idxs.length) { toast("请先选择要删除的行", "error"); return; }
      if (table === "合同订单") { tryCascadeDelete(idxs); return; }
      for (const i of idxs) state.data[table].splice(i, 1);
      state.selection = new Set();
      state.dirty = true;
      markAuditAction("delete_row");
      recomputeDerived(); renderGrid(); renderCounts();
    } else if (act === "dup") {
      const idxs = selectedRowIndexes(table);
      if (!idxs.length) { toast("请先选择要重复的行", "error"); return; }
      const news = [];
      for (const i of idxs) news.push({ ...state.data[table][i], "记录ID": newLocalId() });
      const at = Math.max(...idxs) + 1;
      state.data[table].splice(at, 0, ...news);
      state.selection = new Set(news.map((rec) => rec["记录ID"]));
      state.dirty = true;
      markAuditAction("duplicate_row");
      recomputeDerived(); renderGrid(); renderCounts();
      toast(`已重复 ${news.length} 行`);
    } else if (act === "copy") {
      copySelection(table);
    } else if (act === "export") {
      openExportModal();
    } else if (act === "rename" && table === "发货批次") {
      renameBatch();
    } else if (act === "split" && table === "发货批次") {
      splitBatch();
    }
  });
});

function tryCascadeDelete(idxs) {
  const jobs = [...new Set(idxs.map((i) => String(state.data["合同订单"][i]?.["JOB No"] || "")).filter(Boolean))];
  if (!jobs.length) {
    for (const i of idxs) state.data["合同订单"].splice(i, 1);
    state.selection = new Set();
    state.dirty = true;
    markAuditAction("delete_contract_draft");
    recomputeDerived(); renderGrid(); renderCounts(); renderSummary();
    toast("已删除无 JOB No 的合同草稿行");
    return true;
  }
  const list = jobs.join("、");
  if (!confirm("确定删除订单 " + list + "？\n这将删除该 JOB 在【全部六表】的所有数据（合同/付款条件/设备台账/发货批次/开票/回款）。")) return false;
  if (!confirm("再次确认：删除 " + list + " 的全部数据？保存数据库前仍可通过关闭程序放弃本次更改。")) return false;
  const jset = new Set(jobs);
  for (const t of Object.keys(state.schema)) {
    state.data[t] = state.data[t].filter((r) => !jset.has(String(r["JOB No"] || "")));
  }
  state.selection = new Set();
  state.jobFilter = null; // 删除的 JOB 可能正被筛，清筛选看全貌
  state.customerFilter = null;
  state.dirty = true;
  markAuditAction("delete_order");
  recomputeDerived(); renderGrid(); renderCounts(); renderSummary();
  toast("已删除 " + jobs.length + " 个订单（六表全部数据）");
  return true;
}

function renameBatch() {
  const table = "发货批次";
  const idxs = selectedRowIndexes("发货批次");
  if (!idxs.length) { toast("请先选择要重命名的批次行", "error"); return; }
  const rec = state.data[table][idxs[0]];
  const job = String(rec["JOB No"] || "");
  const oldName = String(rec["发货批次"] || "");
  if (!job || !oldName) { toast("该行缺少 JOB No / 发货批次", "error"); return; }
  const newName = prompt(`将 ${job} 的批次「${oldName}」重命名为：`, oldName);
  if (newName === null || newName.trim() === "" || newName.trim() === oldName) return;
  const nw = newName.trim();
  let touched = 0;
  const fix = (r) => String(r["JOB No"] || "") === job;
  for (const d of state.data["设备台账"]) {
    if (fix(d) && String(d["发货批次"] || "") === oldName) { d["发货批次"] = nw; touched++; }
  }
  for (const x of state.data["发货批次"]) {
    if (fix(x) && String(x["发货批次"] || "") === oldName) { x["发货批次"] = nw; touched++; }
  }
  for (const t of ["开票记录", "回款记录"]) {
    for (const r of state.data[t]) {
      if (!fix(r)) continue;
      const bs = coverageValues(r["覆盖批次"]);
      if (bs.includes(oldName)) {
        r["覆盖批次"] = bs.map((b) => (b === oldName ? nw : b)).join(";");
        touched++;
      }
    }
  }
  // 发货批次去重：同 (JOB, 批次) 保留有数据的那条（台数多/有出荷日的优先）
  const best = new Map();
  for (const x of state.data["发货批次"]) {
    const k = x["JOB No"] + "\u0001" + x["发货批次"];
    const cur = best.get(k);
    if (!cur || Number(x["台数"] || 0) > Number(cur["台数"] || 0) ||
        (Number(x["台数"] || 0) === Number(cur["台数"] || 0) && x["出荷日"] && !cur["出荷日"])) {
      best.set(k, x);
    }
  }
  state.data["发货批次"] = [...best.values()];
  state.dirty = true;
  markAuditAction("rename_shipment_batch");
  recomputeDerived(); renderGrid(); renderCounts();
  toast(`已重命名批次 ${oldName} → ${nw}（同步 ${touched} 处）`, "ok");
}

function splitBatch() {
  const table = "发货批次";
  const idxs = selectedRowIndexes("发货批次");
  if (!idxs.length) { toast("请先选择要拆分的批次行", "error"); return; }
  const rec = state.data[table][idxs[0]];
  const job = s(rec["JOB No"]), src = s(rec["发货批次"]);
  if (!job || !src) { toast("该行缺少 JOB No / 发货批次", "error"); return; }
  const devIdxs = state.data["设备台账"]
    .map((d, i) => ({ d, i }))
    .filter((x) => s(x.d["JOB No"]) === job && s(x.d["发货批次"]) === src)
    .map((x) => x.i);
  if (!devIdxs.length) { toast(`批次「${src}」无设备`, "error"); return; }
  const groups = {};
  for (const i of devIdxs) {
    const m = s(state.data["设备台账"][i]["设备型号"]) || "（无型号）";
    (groups[m] ||= []).push(i);
  }
  const existing = new Set(state.data["发货批次"]
    .filter((b) => s(b["JOB No"]) === job).map((b) => s(b["发货批次"])));
  let n = 1; while (existing.has(String(n))) n++;
  $("splitTitle").textContent = `拆分 ${job} 批次「${src}」（共 ${devIdxs.length} 台）→ 勾选要移出的设备`;
  $("splitTarget").value = String(n);
  setDateInputValue("splitShipDate", rec["出荷日"]);
  $("splitDevList").innerHTML = Object.entries(groups).map(([m, list]) => {
    const rows = list.map((i) => {
      const d = state.data["设备台账"][i];
      const price = Number(d["未税单价"]) || 0;
      return `<label class="cf-item split-dev" data-idx="${i}"><input type="checkbox"><span class="cf-v">${esc(s(d["製造番号"]) || "(无番号)")}</span><span class="cf-c">${price.toLocaleString()}</span></label>`;
    }).join("");
    return `<div class="split-group"><label class="split-group-h"><input type="checkbox" class="split-grp-all"> <b>${esc(m)}</b>（${list.length} 台）</label><div class="split-group-body">${rows}</div></div>`;
  }).join("");
  state._split = { job, src, rec, devIdxs, groups };
  updateSplitPreview();
  $("splitModal").classList.remove("hidden");
}
function splitSelected() {
  return [...document.querySelectorAll("#splitDevList .split-dev input:checked")]
    .map((c) => Number(c.closest(".split-dev").dataset.idx));
}
function updateSplitPreview() {
  if (!state._split) return;
  const { devIdxs, groups } = state._split;
  const selset = new Set(splitSelected());
  const moved = [], remain = [];
  for (const [m, list] of Object.entries(groups)) {
    const mv = list.filter((i) => selset.has(i)).length;
    moved.push(`${m}:${mv}`); remain.push(`${m}:${list.length - mv}`);
  }
  const n = selset.size;
  $("splitPreview").textContent =
    `将移动 ${n} 台（${moved.join("，") || "无"}）；原批次剩 ${devIdxs.length - n} 台（${remain.join("，")}）`;
}
function closeSplit() { $("splitModal").classList.add("hidden"); state._split = null; }

$("splitDevList").addEventListener("change", (e) => {
  const grpAll = e.target.closest(".split-grp-all");
  if (grpAll) {
    grpAll.closest(".split-group").querySelectorAll(".split-dev input")
      .forEach((c) => { c.checked = grpAll.checked; });
  } else if (e.target.closest(".split-dev")) {
    const g = e.target.closest(".split-group");
    const boxes = g.querySelectorAll(".split-dev input");
    g.querySelector(".split-grp-all").checked = [...boxes].every((c) => c.checked);
  }
  updateSplitPreview();
});
$("splitOk").addEventListener("click", () => {
  const sp = state._split; if (!sp) return;
  const target = ($("splitTarget").value || "").trim();
  const shipDate = $("splitShipDate").value || "";
  if (!target) { toast("请填目标批次名", "error"); return; }
  if (target === sp.src) { toast("目标批次不能与源批次相同", "error"); return; }
  const sel = splitSelected();
  if (!sel.length) { toast("请勾选至少 1 台设备", "error"); return; }
  for (const i of sel) state.data["设备台账"][i]["发货批次"] = target;
  let targetRow = state.data["发货批次"].find((b) => s(b["JOB No"]) === sp.job && s(b["发货批次"]) === target);
  if (!targetRow) {
    state.data["发货批次"].push({ "记录ID": newLocalId(), "JOB No": sp.job, "发货批次": target, "出荷日": shipDate });
  } else if (shipDate) {
    targetRow["出荷日"] = shipDate;
  }
  recomputeDerived();
  state.dirty = true;
  markAuditAction("split_shipment_batch");
  closeSplit();
  renderGrid(); renderCounts();
  toast(`已把 ${sel.length} 台设备移到批次「${target}」`, "ok");
});
$("splitCancel").addEventListener("click", closeSplit);
$("splitClose").addEventListener("click", closeSplit);
document.addEventListener("keydown", (e) => { if (e.key === "Escape") closeSplit(); });

// 开票/回款覆盖范围：批次入口整批选择，製造番号入口逐台选择。
// draftRecord 用于独立录入窗口，应用覆盖范围前不写入正式表。
function openCoverageModal(table, ri, field, draftRecord = null) {
  if (!["开票记录", "回款记录"].includes(table)) return;
  const rec = draftRecord || state.data[table]?.[ri];
  if (!rec) return;
  const mode = field === "覆盖批次" ? "batch" : "serial";
  const job = s(rec["JOB No"]);
  const devices = state.data["设备台账"]
    .map((device, index) => ({ device, index }))
    .filter(({ device }) => s(device["JOB No"]) === job);
  const selectedSerials = new Set(coverageValues(rec["覆盖製造番号"]));
  const selectedBatches = new Set(coverageValues(rec["覆盖批次"]));
  const groups = new Map();
  for (const item of devices) {
    const batch = s(item.device["发货批次"]) || "（无批次）";
    if (!groups.has(batch)) groups.set(batch, []);
    groups.get(batch).push(item);
  }
  for (const shipment of state.data["发货批次"]) {
    if (s(shipment["JOB No"]) !== job) continue;
    const batch = s(shipment["发货批次"]);
    if (batch && !groups.has(batch)) groups.set(batch, []);
  }
  $("coverageTitle").textContent = mode === "batch"
    ? `${table === "回款记录" ? "回款" : "开票"}覆盖批次`
    : `${table === "回款记录" ? "回款" : "开票"}覆盖製造番号`;
  $("coverageContext").textContent = `${job || "（未填 JOB）"} · ${s(rec["客户"]) || "（无客户）"} · ${s(rec["款类"]) || "（未选款类）"} · ${mode === "batch" ? "勾选批次后带入该批全部设备" : "每个勾选框仅代表一台设备"}`;
  $("coverageSearch").value = "";
  $("coverageSelectVisible").classList.toggle("hidden", mode === "serial");
  $("coverageSelectVisible").textContent = "勾选当前批次";
  $("coverageManualBatchLabel").classList.toggle("hidden", mode !== "batch");
  $("coverageManualSerialLabel").classList.toggle("hidden", mode !== "serial");
  $("coverageSafety").textContent = mode === "batch"
    ? "每个批次会带入该批全部设备；保存前还会再做关联校验。"
    : "请按实际开票/回款范围逐台勾选；覆盖批次会自动生成。";
  $("coverageManualBatch").value = s(rec["覆盖批次"]);
  $("coverageManualSerial").value = s(rec["覆盖製造番号"]);
  $("coverageList").innerHTML = groups.size ? [...groups.entries()].map(([batch, items]) => {
    const selectable = items.filter(({ device }) => s(device["製造番号"]));
    const rows = items.map(({ device, index }) => {
      const serial = s(device["製造番号"]);
      const checked = serial && (coverageContains(rec["覆盖製造番号"], serial)
        || (!selectedSerials.size && selectedBatches.has(s(device["发货批次"]))));
      const search = [batch, serial, device["機番"], device["设备型号"], device["PO No"]].map(s).join(" ").toLowerCase();
      const rowTag = mode === "serial" ? "label" : "div";
      const selector = mode === "serial"
        ? `<input type="checkbox" class="coverage-device-check" data-index="${index}" ${checked ? "checked" : ""} ${serial ? "" : "disabled"}>`
        : '<span class="coverage-device-marker">•</span>';
      return `<${rowTag} class="coverage-device${mode === "batch" ? " coverage-device-readonly" : ""}" data-search="${esc(search)}">` +
        selector +
        `<span class="serial">${esc(serial || "（无番号，不可勾选）")}</span>` +
        `<span>${esc(s(device["设备型号"]) || "—")}</span>` +
        `<span class="meta">机番 ${esc(s(device["機番"]) || "—")} · ${Number(device["未税单价"] || 0).toLocaleString()}</span></${rowTag}>`;
    }).join("");
    const allChecked = selectedBatches.has(batch) || (selectable.length && selectable.every(({ device }) =>
      coverageContains(rec["覆盖製造番号"], s(device["製造番号"]))
      || (!selectedSerials.size && selectedBatches.has(s(device["发货批次"])))));
    const groupHead = mode === "batch"
      ? `<label class="coverage-group-head"><input type="checkbox" class="coverage-group-all" data-batch-key="${esc(batch)}" ${allChecked ? "checked" : ""} ${batch === "（无批次）" ? "disabled" : ""}><b>批次 ${esc(batch)}</b><span class="coverage-group-meta">${items.length} 台</span></label>`
      : `<div class="coverage-group-head"><b>批次 ${esc(batch)}</b><span class="coverage-group-meta">${items.length} 台 · 请逐台勾选</span></div>`;
    return `<div class="coverage-group">${groupHead}${rows}</div>`;
  }).join("") : '<div class="coverage-empty">该 JOB 尚无设备。请展开下方“手工输入”填批次，或先到设备台账建设备。</div>';
  state._coverage = {
    table, ri, job, mode, record: rec, draft: !!draftRecord,
    deviceIndexes: devices.map((x) => x.index),
    batchIndexes: new Map([...groups.entries()].map(([batch, items]) =>
      [batch, items.map(({ index }) => index)])),
  };
  updateCoverageSummary();
  $("coverageModal").classList.remove("hidden");
}

function coverageSelectedIndexes() {
  if (state._coverage?.mode === "batch") {
    return [...document.querySelectorAll("#coverageList .coverage-group-all:checked")]
      .flatMap((box) => state._coverage.batchIndexes.get(box.dataset.batchKey) || []);
  }
  return [...document.querySelectorAll("#coverageList .coverage-device-check:checked")]
    .map((box) => Number(box.dataset.index));
}

function coverageSelectedBatches() {
  if (state._coverage?.mode !== "batch") return [];
  return [...document.querySelectorAll("#coverageList .coverage-group-all:checked")]
    .map((box) => box.dataset.batchKey)
    .filter((batch) => batch && batch !== "（无批次）");
}

function updateCoverageGroupChecks() {
  if (state._coverage?.mode !== "serial") return;
  document.querySelectorAll("#coverageList .coverage-group").forEach((group) => {
    const boxes = [...group.querySelectorAll(".coverage-device-check:not(:disabled)")];
    const all = group.querySelector(".coverage-group-all");
    if (all) {
      all.checked = boxes.length > 0 && boxes.every((box) => box.checked);
      all.indeterminate = boxes.some((box) => box.checked) && !all.checked;
    }
  });
}

function updateCoverageSummary() {
  const indexes = coverageSelectedIndexes();
  const batches = new Set(indexes.map((index) => s(state.data["设备台账"][index]?.["发货批次"])));
  const selectedBatchCount = coverageSelectedBatches().length;
  $("coverageSummary").textContent = indexes.length || selectedBatchCount
    ? (state._coverage?.mode === "batch"
      ? `已选 ${selectedBatchCount} 个批次 · 将覆盖 ${indexes.length} 台设备`
      : `已逐台选择 ${indexes.length} 台 · 覆盖 ${[...batches].filter(Boolean).length} 个批次`)
    : (state._coverage?.mode === "batch"
      ? "尚未选择批次；无设备订单可使用下方手工输入。"
      : "尚未逐台勾选设备；历史番号可使用下方手工输入。");
}

function closeCoverageModal() {
  $("coverageModal").classList.add("hidden");
  state._coverage = null;
}

$("coverageList").addEventListener("change", (e) => {
  const groupAll = e.target.closest(".coverage-group-all");
  if (groupAll) {
    groupAll.closest(".coverage-group").querySelectorAll(".coverage-device-check:not(:disabled)")
      .forEach((box) => { box.checked = groupAll.checked; });
  }
  updateCoverageGroupChecks();
  updateCoverageSummary();
});
$("coverageSearch").addEventListener("input", (e) => {
  const query = e.target.value.trim().toLowerCase();
  document.querySelectorAll("#coverageList .coverage-device").forEach((row) => {
    row.classList.toggle("hidden-by-search", !!query && !row.dataset.search.includes(query));
  });
  document.querySelectorAll("#coverageList .coverage-group").forEach((group) => {
    group.style.display = [...group.querySelectorAll(".coverage-device")]
      .some((row) => !row.classList.contains("hidden-by-search")) ? "" : "none";
  });
});
$("coverageSelectVisible").addEventListener("click", () => {
  document.querySelectorAll("#coverageList .coverage-group:not([style*='display: none']) .coverage-group-all:not(:disabled)")
    .forEach((box) => { box.checked = true; });
  updateCoverageGroupChecks();
  updateCoverageSummary();
});
$("coverageClear").addEventListener("click", () => {
  document.querySelectorAll("#coverageList .coverage-device-check, #coverageList .coverage-group-all")
    .forEach((box) => { box.checked = false; });
  $("coverageManualBatch").value = "";
  $("coverageManualSerial").value = "";
  updateCoverageGroupChecks();
  updateCoverageSummary();
});
$("coverageApply").addEventListener("click", () => {
  const context = state._coverage;
  if (!context) return;
  const rec = context.record || state.data[context.table]?.[context.ri];
  if (!rec) return closeCoverageModal();
  const indexes = coverageSelectedIndexes();
  let serials, batches;
  const selectedBatches = coverageSelectedBatches();
  if (context.mode === "batch" && selectedBatches.length) {
    serials = [...new Set(indexes.map((index) => s(state.data["设备台账"][index]["製造番号"])).filter(Boolean))];
    batches = selectedBatches;
  } else if (indexes.length) {
    serials = [...new Set(indexes.map((index) => s(state.data["设备台账"][index]["製造番号"])).filter(Boolean))];
    batches = [...new Set(indexes.map((index) => s(state.data["设备台账"][index]["发货批次"])).filter(Boolean))];
  } else {
    serials = coverageValues($("coverageManualSerial").value);
    batches = coverageValues($("coverageManualBatch").value);
  }
  const meaningfulPayment = context.table === "回款记录"
    && (s(rec["款类"]) || s(rec["回款日"]) || Number(rec["含税金额"]));
  if (meaningfulPayment && context.deviceIndexes.length && !serials.length && !batches.length) {
    toast("该 JOB 有设备，回款必须勾选设备或填覆盖批次", "error");
    return;
  }
  rec["覆盖製造番号"] = serials.join(";");
  rec["覆盖批次"] = batches.join(";");
  if (context.draft) {
    closeCoverageModal();
    updateEntryCoveragePreview();
    toast(`已带入 ${batches.length} 个批次 / ${indexes.length} 台设备`, "ok");
    return;
  }
  state.dirty = true;
  markAuditAction("coverage_edit");
  recomputeDerived();
  closeCoverageModal();
  renderGrid();
  renderCounts();
  renderSummary();
  toast(`已应用 ${serials.length ? serials.length + " 台设备" : batches.length + " 个批次"}`, "ok");
});
$("coverageCancel").addEventListener("click", closeCoverageModal);
$("coverageClose").addEventListener("click", closeCoverageModal);
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !$("coverageModal").classList.contains("hidden")) {
    e.stopImmediatePropagation();
    closeCoverageModal();
  }
});

// 导出筛选结果到 Excel（可选字段）
function openExportModal() {
  const table = state.tab;
  const fields = fieldsOf(table);
  const n = visibleRows(table).length;
  $("exportTitle").textContent = `导出「${table}」筛选结果（${n} 行）`;
  $("exportFields").innerHTML = fields.map((f) =>
    `<label class="cf-item"><input type="checkbox" data-f="${esc(f.name)}" checked><span class="cf-v">${esc(f.name)}${f.derived ? " (自动)" : ""}</span></label>`
  ).join("");
  $("exportAll").checked = true;
  updateExportCount();
  $("exportModal").classList.remove("hidden");
}
function updateExportCount() {
  const n = visibleRows(state.tab).length;
  const nf = document.querySelectorAll("#exportFields input:checked").length;
  $("exportCount").textContent = `将导出 ${n} 行 × ${nf} 个字段  →  ~/Downloads/<表>_导出_<时间>.xlsx`;
}
function closeExport() { $("exportModal").classList.add("hidden"); }
function doExport() {
  const table = state.tab;
  const fields = [...document.querySelectorAll("#exportFields input:checked")].map((c) => c.dataset.f);
  if (!fields.length) { toast("请至少勾选一个字段", "error"); return; }
  const rows = visibleRows(table).map((i) => state.data[table][i]);
  if (!rows.length) { toast("当前筛选结果为空", "error"); return; }
  setStatus(`导出 ${rows.length} 行…`);
  call("export_xlsx", table, rows, fields).then((r) => {
    closeExport();
    setStatus(`已导出：${r.path}（${r.rows} 行 × ${r.fields} 列）`);
    toast(`已导出 ${r.rows} 行到 Downloads`, "ok");
    return call("open_path", r.path);
  }).catch((e) => { setStatus(String(e), "error"); toast(String(e), "error"); });
}
$("exportFields").addEventListener("change", () => {
  const boxes = document.querySelectorAll("#exportFields input");
  $("exportAll").checked = [...boxes].every((c) => c.checked);
  updateExportCount();
});
$("exportAll").addEventListener("change", (e) => {
  document.querySelectorAll("#exportFields input").forEach((c) => { c.checked = e.target.checked; });
  updateExportCount();
});
$("exportOk").addEventListener("click", doExport);
$("exportCancel").addEventListener("click", closeExport);
$("exportClose").addEventListener("click", closeExport);
document.addEventListener("keydown", (e) => { if (e.key === "Escape") closeExport(); });

// ============ 跨表查询导出（report builder）============
const VIRTUAL_QUERY_TABLES = ["未付款订单", "未回款明细"];
const VIRTUAL_QUERY_SCHEMAS = {
  "未付款订单": [
    { name: "客户", type: "text" }, { name: "JOB No", type: "text" },
    { name: "未回款项数", type: "int" }, { name: "未回收合计", type: "number" },
    { name: "已知未回收合计", type: "number" }, { name: "金额待确认项数", type: "int" },
    { name: "预警等级", type: "text" }, { name: "未回款原因", type: "text" },
  ],
  "未回款明细": [
    { name: "客户", type: "text" }, { name: "JOB No", type: "text" },
    { name: "批次", type: "text" }, { name: "款类", type: "text" },
    { name: "预警等级", type: "text" }, { name: "开票日期", type: "date" },
    { name: "预定回收日期", type: "date" },
    { name: "未回收金额", type: "number" }, { name: "未回收原因", type: "text" },
  ],
};
const PARENTS = {
  "设备台账": ["合同订单", "发货批次"],
  "发货批次": ["合同订单"],
  "付款条件": ["合同订单"],
  "开票记录": ["合同订单", "付款条件"],
  "回款记录": ["合同订单", "付款条件"],
  "合同订单": [],
};
const SHORT = { "合同订单": "合同", "发货批次": "批次", "付款条件": "条款", "设备台账": "设备", "开票记录": "开票", "回款记录": "回款" };
let _contractByJob = Object.create(null), _batchByJobBatch = {}, _termByJobKind = {};
let _unpaidRows = [];

function querySchema(table) {
  if (VIRTUAL_QUERY_SCHEMAS[table]) return VIRTUAL_QUERY_SCHEMAS[table];
  return (state.schema[table] || []).map((f) => ({ name: f[0], type: f[1] }));
}

function queryRows(table) {
  if (table === "未回款明细") return _unpaidRows;
  if (table === "未付款订单") {
    const groups = new Map();
    const severity = { "①已逾期": 0, "②临近": 1, "③未到期": 2, "④待确认": 3 };
    for (const row of _unpaidRows) {
      const job = s(row["JOB No"]);
      const key = `${job}\u0001${s(row["客户"])}`;
      const group = groups.get(key) || {
        "客户": row["客户"], "JOB No": job, "未回款项数": 0,
        "已知未回收合计": 0, "金额待确认项数": 0, "预警等级": new Set(), "未回款原因": new Set(),
      };
      group["未回款项数"] += 1;
      const amount = row["未回收金额"];
      if (amount === null || amount === undefined || amount === "" || !Number.isFinite(Number(amount))) {
        group["金额待确认项数"] += 1;
      } else {
        group["已知未回收合计"] += Math.round(Number(amount) * 100);
      }
      if (s(row["预警等级"])) group["预警等级"].add(s(row["预警等级"]));
      if (s(row["未回收原因"])) group["未回款原因"].add(s(row["未回收原因"]));
      groups.set(key, group);
    }
    return [...groups.values()].map((group) => ({
      ...group,
      "已知未回收合计": group["已知未回收合计"] / 100,
      "未回收合计": group["金额待确认项数"] ? null : group["已知未回收合计"] / 100,
      "预警等级": [...group["预警等级"]].sort((a, b) => (severity[a] ?? 9) - (severity[b] ?? 9)).join(" / "),
      "未回款原因": [...group["未回款原因"]].join("；"),
    }));
  }
  return state.data[table] || [];
}

async function refreshUnpaidRows() {
  const rows = await call("get_unpaid_rows", state.data, state.rules);
  _unpaidRows = Array.isArray(rows) ? rows : (rows?.rows || []);
}
function buildLookups() {
  _contractByJob = Object.create(null);
  for (const c of state.data["合同订单"]) _contractByJob[s(c["JOB No"])] = c;
  _batchByJobBatch = {};
  for (const b of state.data["发货批次"]) _batchByJobBatch[s(b["JOB No"]) + "\u0001" + s(b["发货批次"])] = b;
  _termByJobKind = {};
  for (const t of state.data["付款条件"]) _termByJobKind[s(t["JOB No"]) + "\u0001" + s(t["款类"])] = t;
}
function getJoined(base, parent, rec) {
  if (parent === "合同订单") return _contractByJob[s(rec["JOB No"])];
  if (parent === "发货批次") return _batchByJobBatch[s(rec["JOB No"]) + "\u0001" + s(rec["发货批次"])];
  if (parent === "付款条件") return _termByJobKind[s(rec["JOB No"]) + "\u0001" + s(rec["款类"])];
  return null;
}
function qbTables(base) {
  return VIRTUAL_QUERY_SCHEMAS[base] ? [base] : [base, ...(PARENTS[base] || [])];
}
function qbFieldList(base) {
  const out = [];
  const baseNames = new Set(querySchema(base).map((field) => field.name));
  for (const t of qbTables(base)) {
    const isBase = (t === base);
    for (const f of querySchema(t)) {
      const name = f.name, type = f.type;
      if (!isBase && baseNames.has(name)) continue;
      out.push({ table: t, name, type, label: isBase ? name : `${SHORT[t] || t}.${name}` });
    }
  }
  return out;
}
function openQueryBuilder() {
  if (!state.data) return;
  buildLookups();
  const tables = [...VIRTUAL_QUERY_TABLES, ...Object.keys(state.schema)];
  $("qbBase").innerHTML = tables.map((t) => `<option value="${esc(t)}">${esc(t)}</option>`).join("");
  $("qbBase").value = "未付款订单";
  renderQueryBuilder();
  $("qbCount").textContent = "正在计算未回款口径…";
  refreshUnpaidRows().then(() => renderQueryBuilder()).catch((err) => {
    $("qbCount").textContent = "未回款数据加载失败";
    toast(String(err), "error");
  });
}
function renderQueryBuilder() {
  const base = $("qbBase").value;
  const fields = qbFieldList(base);
  const defaultChecked = VIRTUAL_QUERY_SCHEMAS[base] ? " checked" : "";
  $("qbFields").innerHTML = qbTables(base).map((t) => {
    const isBase = (t === base);
    const items = fields.filter((f) => f.table === t).map((f) =>
      `<label class="cf-item"><input type="checkbox"${defaultChecked} data-t="${esc(f.table)}" data-n="${esc(f.name)}" data-type="${f.type}" data-label="${esc(f.label)}"><span class="cf-v">${esc(f.label)}</span></label>`
    ).join("");
    return `<div class="qb-group"><div class="qb-group-h">${isBase ? esc(t) + "（基础表）" : "← " + esc(t)}</div><div class="qb-group-body">${items}</div></div>`;
  }).join("");
  $("qbFilters").innerHTML = "";
  $("qbPreview").innerHTML = "";
  $("qbCount").textContent = "";
}
function qbAddFilterRow() {
  const fields = qbFieldList($("qbBase").value);
  const opts = fields.map((f) =>
    `<option data-t="${esc(f.table)}" data-n="${esc(f.name)}" data-type="${f.type}">${esc(f.label)}</option>`).join("");
  const tr = document.createElement("div");
  tr.className = "qb-filter";
  tr.innerHTML = `<select class="qb-f-field">${opts}</select>
    <select class="qb-f-op">
      <option value="eq">等于</option><option value="contains">包含</option><option value="ne">不等于</option>
      <option value="gt">大于</option><option value="lt">小于</option>
      <option value="empty">为空</option><option value="notempty">不为空</option>
    </select>
    <input class="qb-f-val" placeholder="输入值或选择建议" aria-label="筛选值"><datalist></datalist>
    <button class="qb-f-del" title="删除条件">✕</button>`;
  $("qbFilters").appendChild(tr);
  const f0 = fields[0];
  if (f0) populateValueSelect(tr.querySelector(".qb-f-val"), f0.table, f0.name);
}
function distinctValues(table, name) {
  const set = new Set();
  for (const r of queryRows(table)) {
    const v = s(r[name]);
    if (v !== "") set.add(v);
  }
  const arr = [...set];
  if (arr.length && arr.every((v) => !isNaN(Number(v)))) arr.sort((a, b) => Number(a) - Number(b));
  else arr.sort((a, b) => a.localeCompare(b, "zh"));
  return arr;
}
let qbValueListId = 0;
function populateValueSelect(sel, table, name) {
  const vals = distinctValues(table, name);
  const suggestions = sel.parentElement.querySelector("datalist");
  if (!suggestions.id) suggestions.id = "qbValues-" + (++qbValueListId);
  sel.setAttribute("list", suggestions.id);
  sel.value = "";
  suggestions.innerHTML = vals.map((v) => `<option value="${esc(v)}"></option>`).join("");
}
function readFilters() {
  return [...document.querySelectorAll("#qbFilters .qb-filter")].map((tr) => {
    const opt = tr.querySelector(".qb-f-field").selectedOptions[0];
    return {
      table: opt.dataset.t, name: opt.dataset.n, type: opt.dataset.type,
      op: tr.querySelector(".qb-f-op").value,
      value: tr.querySelector(".qb-f-val").value,
    };
  });
}
function _numOrStr(x) { const n = Number(x); return isNaN(n) ? s(x) : n; }
function matchFilter(value, flt) {
  const v = s(value);
  if (flt.op === "empty") return v === "";
  if (flt.op === "notempty") return v !== "";
  const target = s(flt.value);
  if (target === "") return true;  // 未选值 → 该条件不生效（避免空筛）
  if (flt.op === "eq") return v === target;
  if (flt.op === "contains") return v.toLocaleLowerCase().includes(target.toLocaleLowerCase());
  if (flt.op === "ne") return v !== target;
  if ((flt.op === "gt" || flt.op === "lt") && v === "") return false;
  if (flt.op === "gt") return _numOrStr(v) > _numOrStr(target);
  if (flt.op === "lt") return _numOrStr(v) < _numOrStr(target);
  return true;
}
function runQuery() {
  const base = $("qbBase").value;
  const selFields = [...document.querySelectorAll("#qbFields input:checked")].map((c) => ({
    table: c.dataset.t, name: c.dataset.n, type: c.dataset.type, label: c.dataset.label,
  }));
  const filters = readFilters();
  const recs = queryRows(base);
  const rows = [];
  for (const r of recs) {
    const get = (table, name) => (table === base ? r[name] : (getJoined(base, table, r) || {})[name]);
    let keep = true;
    for (const flt of filters) {
      if (!matchFilter(get(flt.table, flt.name), flt)) { keep = false; break; }
    }
    if (keep) {
      const row = {};
      for (const f of selFields) row[f.label] = get(f.table, f.name);
      rows.push(row);
    }
  }
  return { fields: selFields, rows };
}
async function qbDoPreview() {
  if (VIRTUAL_QUERY_SCHEMAS[$("qbBase").value]) {
    try { await refreshUnpaidRows(); }
    catch (err) { toast(String(err), "error"); return; }
  }
  const { fields, rows } = runQuery();
  if (!fields.length) { toast("请至少勾选一个输出字段", "error"); return; }
  $("qbCount").textContent = `符合 ${rows.length} 行 × ${fields.length} 列`;
  const head = `<tr>${fields.map((f) => `<th>${esc(f.label)}</th>`).join("")}</tr>`;
  const body = rows.map((r) =>
    `<tr>${fields.map((f) => `<td>${esc(f.type === "number" && r[f.label] == null ? "待确认" : r[f.label])}</td>`).join("")}</tr>`).join("");
  $("qbPreview").innerHTML = `<thead>${head}</thead><tbody>${body}</tbody>`;
}
async function qbDoExport() {
  if (VIRTUAL_QUERY_SCHEMAS[$("qbBase").value]) {
    try { await refreshUnpaidRows(); }
    catch (err) { toast(String(err), "error"); return; }
  }
  const { fields, rows } = runQuery();
  if (!fields.length) { toast("请至少勾选一个输出字段", "error"); return; }
  if (!rows.length) { toast("查询结果为空", "error"); return; }
  const exportFields = fields.map((f) => ({ name: f.label, type: f.type }));
  setStatus(`导出 ${rows.length} 行…`);
  call("export_xlsx", $("qbBase").value, rows, exportFields).then((r) => {
    setStatus(`已导出：${r.path}（${r.rows} 行 × ${r.fields} 列）`);
    toast(`已导出 ${r.rows} 行到 Downloads`, "ok");
    return call("open_path", r.path);
  }).catch((e) => { setStatus(String(e), "error"); toast(String(e), "error"); });
}
window.openQueryView = () => {
  document.querySelectorAll("main > .panel").forEach((panel) => panel.classList.add("hidden"));
  $("panel-跨表查询").classList.remove("hidden");
  document.querySelectorAll(".tab, .erp-nav-item").forEach((b) => b.classList.remove("active"));
  document.querySelector('[data-view="跨表查询"]')?.classList.add("active");
  openQueryBuilder();
};
$("qbBase").addEventListener("change", () => {
  renderQueryBuilder();
  if (VIRTUAL_QUERY_SCHEMAS[$("qbBase").value]) {
    refreshUnpaidRows().then(() => renderQueryBuilder()).catch((err) => toast(String(err), "error"));
  }
});
$("qbAddFilter").addEventListener("click", qbAddFilterRow);
$("qbRun").addEventListener("click", qbDoPreview);
$("qbExport").addEventListener("click", qbDoExport);
$("qbFilters").addEventListener("click", (e) => {
  const del = e.target.closest(".qb-f-del");
  if (del) del.closest(".qb-filter").remove();
});
$("qbFilters").addEventListener("change", (e) => {
  const fieldSel = e.target.closest(".qb-f-field");
  if (fieldSel) {
    const opt = fieldSel.selectedOptions[0];
    const tr = fieldSel.closest(".qb-filter");
    populateValueSelect(tr.querySelector(".qb-f-val"), opt.dataset.t, opt.dataset.n);
    return;
  }
  const opSel = e.target.closest(".qb-f-op");
  if (opSel) {
    const op = opSel.value;
    opSel.closest(".qb-filter").querySelector(".qb-f-val").style.display =
      (op === "empty" || op === "notempty") ? "none" : "";
  }
});

function copySelection(table) {
  const idxs = selectedRowIndexes(table);
  if (!idxs.length) { toast("请先选择行（点击行号区域）", "error"); return; }
  const fields = fieldsOf(table).map((f) => f.name);
  const lines = [fields.join("\t")];
  for (const i of idxs) {
    lines.push(fields.map((f) => String(val(state.data[table][i], f))).join("\t"));
  }
  navigator.clipboard.writeText(lines.join("\n")).then(() =>
    toast(`已复制 ${idxs.length} 行到剪贴板`)).catch(() => {
    const ta = document.createElement("textarea");
    ta.value = lines.join("\n");
    document.body.appendChild(ta); ta.select();
    document.execCommand("copy"); ta.remove();
    toast(`已复制 ${idxs.length} 行到剪贴板`);
  });
}

$("gridBody").addEventListener("paste", (e) => {
  const tr = e.target.closest("tr");
  if (!tr) return;
  e.preventDefault();
  const text = (e.clipboardData || window.clipboardData).getData("text/plain");
  if (!text.trim()) return;
  pasteGrid(state.tab, Number(tr.dataset.ri), e.target.closest("td")?.cellIndex ?? 1, text);
});

function pasteGrid(table, row0, col0, text) {
  const fields = fieldsOf(table);
  const lines = text.replace(/\r/g, "").split("\n").filter((l) => l.trim() !== "");
  if (!lines.length) return;
  const rows = lines.map((l) => l.split("\t"));
  let headerMap = null;
  const first = rows[0].map((x) => x.trim());
  if (first.some((x) => fields.some((f) => f.name === x)) &&
      first.filter((x) => fields.some((f) => f.name === x)).length >= 2) {
    headerMap = first.map((x) => fields.find((f) => f.name === x)?.name || null);
    rows.shift();
  }
  if (!rows.length) return;
  const displayed = visibleRows(table);
  const start = displayed.indexOf(row0);
  if (start < 0) return;
  const targets = displayed.slice(start);
  const ctx = currentContext();
  let invalidDateCount = 0, pastedCellCount = 0;
  for (const [offset, row] of rows.entries()) {
    const mapped = row.map((value, column) => ({
      value,
      field: headerMap
        ? (headerMap[column] ? fields.find((f) => f.name === headerMap[column]) : null)
        : fields[col0 - 1 + column],
    })).filter(({ field }) => field && !field.derived);
    const writable = mapped.filter(({ field, value }) => {
      if (field.type === "date" && !parseDateInput(value).ok) {
        invalidDateCount += 1;
        return false;
      }
      return true;
    });
    if (!writable.length) continue;
    let r = targets[offset];
    if (r === undefined) {
      const rec = { "记录ID": newLocalId() };
      if (ctx.job) rec["JOB No"] = ctx.job;
      if (table === "合同订单" && ctx.customer) rec["客户"] = ctx.customer;
      state.data[table].push(rec);
      r = state.data[table].length - 1;
    }
    for (const { field, value } of writable) {
      updateRec(table, r, field.name, value, true);
      pastedCellCount += 1;
    }
  }
  if (!pastedCellCount) {
    toast(invalidDateCount
      ? `未粘贴：${invalidDateCount} 个日期格式无效，请使用 YYYYMMDD 或日期选择器。`
      : "没有可写入的字段", "error");
    return;
  }
  state.dirty = true;
  markAuditAction("paste_rows");
  recomputeDerived(); renderGrid(); renderCounts();
  toast(`已粘贴 ${rows.length} 行${invalidDateCount ? `，跳过 ${invalidDateCount} 个格式无效的日期单元格` : ""}`,
    invalidDateCount ? "error" : "ok");
}

$("btnClearFilter").addEventListener("click", () => {
  state.colFilters[state.tab] = {};
  state.jobFilter = null;
  state.customerFilter = null;
  delete state.sortBy[state.tab];
  state.filter = "";
  $("filterKeyword").value = "";
  closeColFilter();
  renderGrid();
  toast("已清除筛选和手动排序（含客户与 JOB 跨表筛选）");
});

// 表头：点列名=排序(升→降→取消)；点 ▾=打开该列筛选
$("gridHead").addEventListener("click", (e) => {
  if (e.target.closest(".col-resize-handle")) return;
  const fb = e.target.closest(".col-filt");
  if (fb) { openColFilter(fb.dataset.field); return; }
  const th = e.target.closest("th.col-h");
  if (!th) return;
  const field = th.dataset.field;
  const explicit = state.sortBy[state.tab];
  const cur = explicit || defaultTableSort(state.tab);
  let dir;
  if (!explicit && cur?.field === field) dir = 1;
  else if (!cur || cur.field !== field) dir = 1;
  else if (cur.dir === 1) dir = -1;
  else dir = 0;
  if (dir) state.sortBy[state.tab] = { field, dir };
  else delete state.sortBy[state.tab];
  renderGrid();
});

let _gridResize = null;
$("gridHead").addEventListener("pointerdown", (e) => {
  const handle = e.target.closest(".col-resize-handle");
  if (!handle) return;
  e.preventDefault();
  const field = handle.dataset.resizeField;
  const th = handle.closest("th");
  _gridResize = { table: state.tab, field, startX: e.clientX, startWidth: th.getBoundingClientRect().width };
  handle.setPointerCapture?.(e.pointerId);
  document.body.classList.add("resizing-grid-column");
});
document.addEventListener("pointermove", (e) => {
  if (!_gridResize) return;
  applyColumnWidth(_gridResize.table, _gridResize.field,
    _gridResize.startWidth + e.clientX - _gridResize.startX, false);
});
document.addEventListener("pointerup", () => {
  if (!_gridResize) return;
  persistColumnWidths();
  _gridResize = null;
  document.body.classList.remove("resizing-grid-column");
});
$("btnGridAutofit").addEventListener("click", () => autofitGridColumns(state.tab));
$("btnGridResetWidths").addEventListener("click", () => resetGridColumnWidths(state.tab));

let _cfAllVals = [];
function openColFilter(field) {
  const table = state.tab;
  const isJob = field === "JOB No";
  const isCustomer = field === "客户";
  let recs = visibleRows(table, field).map((index) => state.data[table][index]);
  if (isJob || isCustomer) {
    recs = state.data["合同订单"].filter((rec) => {
      if (isJob && state.customerFilter && !state.customerFilter.has(s(rec["客户"]))) return false;
      if (isCustomer && state.jobFilter && !state.jobFilter.has(s(rec["JOB No"]))) return false;
      return true;
    });
  }
  const dist = new Map();
  for (const r of recs) {
    const k = String(r[field] ?? "");
    dist.set(k, (dist.get(k) || 0) + 1);
  }
  _cfAllVals = [...dist.keys()].sort((a, b) => a.localeCompare(b, "zh"));
  const allCount = _cfAllVals.length;
  state.colFilters[table] = state.colFilters[table] || {};
  const activeSet = isJob ? state.jobFilter
    : isCustomer ? state.customerFilter : state.colFilters[table][field];
  const set = activeSet
    ? new Set(_cfAllVals.filter((value) => activeSet.has(value)))
    : new Set(_cfAllVals);
  $("colfiltTitle").textContent = `${field}（${allCount} 个值${isJob || isCustomer ? "；此列跨表共享" : ""}）`;
  $("colfiltSearch").value = "";
  $("colfiltAll").checked = _cfAllVals.every((value) => set.has(value));
  $("colfiltList").innerHTML = _cfAllVals.map((v) => {
    const lbl = v === "" ? "（空）" : esc(v);
    return `<label class="cf-item"><input type="checkbox" data-v="${esc(v)}" ${set.has(v) ? "checked" : ""}><span class="cf-v">${lbl}</span></label>`;
  }).join("");
  const pop = $("colFilterPop");
  pop.dataset.field = field;
  pop.style.display = "block";
  const th = document.querySelector(`#gridHead th[data-field="${field}"]`);
  if (th) {
    const r = th.getBoundingClientRect();
    pop.style.top = Math.min(r.bottom + 2, window.innerHeight - 340) + "px";
    let left = r.left;
    if (left + 260 > window.innerWidth) left = window.innerWidth - 270;
    pop.style.left = Math.max(8, left) + "px";
  }
}
function cfApply(field, value, checked) {
  const table = state.tab;
  if (field === "JOB No" || field === "客户") {
    const prop = field === "JOB No" ? "jobFilter" : "customerFilter";
    let set = state[prop]
      ? new Set(_cfAllVals.filter((candidate) => state[prop].has(candidate)))
      : new Set(_cfAllVals);
    if (checked) set.add(value); else set.delete(value);
    state[prop] = _cfAllVals.every((candidate) => set.has(candidate)) ? null : set;
    $("colfiltAll").checked = !state[prop];
    renderGrid();
    return;
  }
  state.colFilters[table] = state.colFilters[table] || {};
  let set = state.colFilters[table][field];
  set = set
    ? new Set(_cfAllVals.filter((candidate) => set.has(candidate)))
    : new Set(_cfAllVals);
  state.colFilters[table][field] = set;
  if (checked) set.add(value); else set.delete(value);
  if (_cfAllVals.every((candidate) => set.has(candidate))) delete state.colFilters[table][field];
  $("colfiltAll").checked = !state.colFilters[table] || !state.colFilters[table][field];
  renderGrid();
}
function closeColFilter() { $("colFilterPop").style.display = "none"; }

$("colfiltSearch").addEventListener("input", (e) => {
  const q = e.target.value.toLowerCase();
  document.querySelectorAll("#colfiltList .cf-item").forEach((el) => {
    el.style.display = el.querySelector(".cf-v").textContent.toLowerCase().includes(q) ? "" : "none";
  });
});
$("colfiltAll").addEventListener("change", (e) => {
  const field = $("colFilterPop").dataset.field;
  const checked = e.target.checked;
  if (field === "JOB No" || field === "客户") {
    const prop = field === "JOB No" ? "jobFilter" : "customerFilter";
    state[prop] = checked ? null : new Set();
    document.querySelectorAll("#colfiltList .cf-item input").forEach((c) => { c.checked = checked; });
    renderGrid();
    return;
  }
  const table = state.tab;
  state.colFilters[table] = state.colFilters[table] || {};
  if (checked) delete state.colFilters[table][field];
  else state.colFilters[table][field] = new Set();
  document.querySelectorAll("#colfiltList .cf-item input").forEach((c) => { c.checked = checked; });
  renderGrid();
});
$("colfiltList").addEventListener("change", (e) => {
  if (e.target.tagName !== "INPUT") return;
  cfApply($("colFilterPop").dataset.field, e.target.dataset.v, e.target.checked);
});
$("colfiltClear").addEventListener("click", () => {
  const field = $("colFilterPop").dataset.field;
  if (field === "JOB No") state.jobFilter = null;
  else if (field === "客户") state.customerFilter = null;
  else if (state.colFilters[state.tab]) delete state.colFilters[state.tab][field];
  closeColFilter();
  renderGrid();
});
$("colfiltClose").addEventListener("click", closeColFilter);
document.addEventListener("mousedown", (e) => {
  const pop = $("colFilterPop");
  if (!pop || pop.style.display === "none") return;
  if (e.target.closest("#colFilterPop") || e.target.closest(".col-filt")) return;
  closeColFilter();
});
document.addEventListener("keydown", (e) => { if (e.key === "Escape") closeColFilter(); });

let _kwTimer = null;
$("filterKeyword").addEventListener("input", (e) => {
  clearTimeout(_kwTimer);
  _kwTimer = setTimeout(() => {
    state.filter = e.target.value;
    renderGrid();
  }, 180);
});

document.querySelectorAll(".tab").forEach((b) =>
  b.addEventListener("click", () => switchTab(b.dataset.tab)));

async function call(name, ...args) {
  return window.ledgerCall(name, args);
}

function applyBackendState(r) {
  if (r.store_path || r.database_path) state.storePath = r.database_path || r.store_path;
  if (r.xlsx_path !== undefined) state.xlsxPath = r.xlsx_path;
  if (r.xlsx_exists !== undefined) state.xlsxExists = !!r.xlsx_exists;
  if (r.data) state.data = r.data;
  if (r.schema) state.schema = r.schema;
  if (r.rules) state.rules = r.rules;
  if (r.version) state.version = r.version;
  if (r.operator_name) state.operatorName = r.operator_name;
  if (r.database_info) state.databaseInfo = r.database_info;
  if (r.revision !== undefined) {
    state.databaseInfo = { ...(state.databaseInfo || {}), revision: r.revision,
      integrity: "ok", last_saved_at: new Date().toISOString().slice(0, 19) };
  }
  if (r.data) recomputeDerived();
  if (state.data && state.schema) renderCounts();
}

function saveSnapshot() {
  return JSON.parse(JSON.stringify({ data: state.data, rules: state.rules }));
}

function acceptSavedSnapshot(r, snapshot) {
  const changed = JSON.stringify({ data: state.data, rules: state.rules }) !== JSON.stringify(snapshot);
  if (changed) {
    const { data, rules, ...metadata } = r;
    applyBackendState(metadata);
    if (rules?.["尾差处理记录"]) state.rules["尾差处理记录"] = rules["尾差处理记录"];
    state.dirty = true;
  } else {
    applyBackendState(r);
    state.dirty = false;
    clearPendingAuditActions();
  }
  return changed;
}

async function saveCurrent(silent = false) {
  if (state._saving) return false;
  state._saving = true;
  const snapshot = saveSnapshot();
  try {
    if (!silent) setStatus("正在校验并保存数据库…");
    const r = await call("save_data", snapshot.data, snapshot.rules, pendingAuditContext());
    const changed = acceptSavedSnapshot(r, snapshot);
    setStatus(`数据库已保存：${r.path}（修订 ${r.revision}）` + (changed ? "；保存期间的新修改尚未保存" : ""));
    if (!silent) toast(changed ? "已保存提交时的数据；新修改仍待保存" : "数据库已通过校验并保存", "ok");
    renderAll();
    return true;
  } catch (err) {
    setStatus(String(err), "error");
    toast(String(err), "error");
    switchTab("摘要");
    renderSummary();
    return false;
  } finally {
    state._saving = false;
  }
}

$("btnSave").addEventListener("click", async () => {
  await saveCurrent(false);
});

$("quickSave").onclick = () => $("btnSave").click();
document.addEventListener("keydown", event => {
  if (!(event.metaKey || event.ctrlKey) || event.key.toLowerCase() !== "s") return;
  event.preventDefault();
  if (state.tab === "报价单" || document.querySelector("dialog[open], .modal:not(.hidden)")) return;
  document.activeElement?.blur();
  $("quickSave").click();
});
$("btnGenerate").addEventListener("click", async () => {
  if (state._saving) { toast("正在保存，请完成后再导出台账", "error"); return; }
  state._saving = true;
  const snapshot = saveSnapshot();
  try {
    setStatus("正在从数据库导出台账…");
    const r = await call("generate", snapshot.data, snapshot.rules, pendingAuditContext("generate_ledger"));
    const changed = acceptSavedSnapshot(r, snapshot);
    const msg = `已生成：${r.out}（未回收 ${r.counts["未回收行数"]} 行，合计 ${Number(r.counts["未回收合计"]).toLocaleString()}）` +
      (r.notice ? `；${r.notice}` : "") + (changed ? "；导出期间的新修改尚未保存，也未包含在此台账中" : "");
    setStatus(msg);
    toast(r.notice ? "台账已导出到备用文件" : "台账已导出", "ok");
    renderAll();
  } catch (err) { setStatus(String(err), "error"); toast(String(err), "error"); }
  finally { state._saving = false; }
});

$("btnEditableExport").addEventListener("click", async () => {
  if (state._saving || state.dirty || state.quoteDirty) return toast("请先保存当前修改，再导出可编辑工作簿", "error");
  const databasePath = state.storePath;
  try {
    await downloadAttachment(await call("editable_download"));
    setStatus("可编辑工作簿已下载" + (state.dirty || state.quoteDirty || state.storePath !== databasePath ? "；导出期间的新修改未包含在此工作簿中" : ""));
    toast("可编辑 Excel 已导出", "ok");
  } catch (error) { toast(String(error), "error"); }
});

$("btnEditableImport").addEventListener("click", async () => {
  if (state._saving || state.dirty || state.quoteDirty) return toast("请先保存当前修改，再导入 Excel 变更", "error");
  const databasePath = state.storePath;
  try {
    const file = await chooseWorkbook();
    const path = file?.name;
    if (!path) return;
    if (state._saving || state.dirty || state.quoteDirty || state.storePath !== databasePath) {
      return toast("选择文件期间数据已修改或数据库已切换，请保存后重新导入", "error");
    }
    const preview = await call("editable_preview", await encodeWorkbook(file));
    if (state.storePath !== databasePath) return toast("数据库已切换，请重新预览", "error");
    const overlay = document.createElement("div");
    overlay.className = "modal-backdrop";
    overlay.setAttribute("role", "dialog");
    overlay.setAttribute("aria-modal", "true");
    overlay.setAttribute("aria-label", "Excel 导入差异预览");
    const blocked = preview.stale || (preview.issues || []).some((issue) => issue.severity === "error");
    overlay.innerHTML = '<div class="modal-card entry-card"><div class="modal-head"><h3>Excel 导入差异预览</h3><button data-cancel>×</button></div>' +
      '<div class="modal-body"><p>' + esc(path) + '</p><p>新增 ' + Number(preview.action_counts["新增"] || 0) +
      '，修改 ' + Number(preview.action_counts["修改"] || 0) + '，删除 ' + Number(preview.action_counts["删除"] || 0) + '</p>' +
      (preview.stale ? '<p class="error">工作簿已过期，请重新导出并编辑。</p>' : '') +
      (preview.issues || []).map((issue) => '<p>' + esc(issue.severity + '：' + issue.msg) + '</p>').join("") +
      (preview.changes || []).map((change) => '<details open><summary>' + esc(change.action + ' · ' + change.table + ' · ' + change.label) +
        '</summary><small>' + esc(change.record_id) + '</small><table><thead><tr><th>字段</th><th>修改前</th><th>修改后</th></tr></thead><tbody>' +
        (change.fields || []).map((field) => '<tr><td>' + esc(field.field + (field.derived ? '（自动计算）' : '')) + '</td><td>' +
          esc(JSON.stringify(field.before)) + '</td><td>' + esc(JSON.stringify(field.after)) + '</td></tr>').join("") + '</tbody></table></details>').join("") +
      '<p data-error role="alert"></p></div><div class="modal-foot"><button data-cancel>取消</button><button class="primary" data-apply' +
      (blocked || !preview.changes.length ? ' disabled' : '') + '>确认以上差异并导入</button></div></div>';
    const close = () => { document.removeEventListener("keydown", escape); overlay.remove(); };
    const escape = (event) => { if (event.key === "Escape" && !state._saving) close(); };
    overlay.querySelectorAll("[data-cancel]").forEach((button) => button.addEventListener("click", close));
    overlay.querySelector("[data-apply]").addEventListener("click", async () => {
      if (state._saving || state.dirty || state.quoteDirty) return toast("预览期间有新的修改，请保存后重新预览", "error");
      if (!confirm("第二次确认：将按预览新增、修改或删除数据库记录，并自动备份。确定执行？")) return;
      state._saving = true;
      const wasInert = document.body.inert;
      document.body.inert = true;
      try {
        const result = await call("confirm_editable_import", preview.token, true, pendingAuditContext("xlsx_import"));
        applyBackendState(result);
        state.dirty = false;
        clearPendingAuditActions();
        close();
        renderAll();
        setStatus("Excel 变更已导入；备份：" + result.backup);
        toast("Excel 变更已导入并形成审计记录", "ok");
      } catch (error) {
        overlay.querySelector("[data-error]").textContent = String(error);
      } finally { document.body.inert = wasInert; state._saving = false; }
    });
    document.addEventListener("keydown", escape);
    document.body.appendChild(overlay);
    overlay.querySelector("[data-cancel]").focus();
  } catch (error) { toast(String(error), "error"); }
});

async function refreshWithFeedback(store) {
  if (state._saving || state._quoteSaving) return toast("正在保存或切换数据库，请稍后再试", "error");
  if ((state.dirty || state.quoteDirty) && !confirm("当前有未保存更改。切换数据库会放弃这些更改，确定继续吗？")) return;
  state._saving = true;
  const previousInert = document.body.inert;
  document.body.inert = true;
  try {
    await refresh(store);
  } catch (err) {
    setStatus("路径切换失败：" + String(err), "error");
    toast("路径切换失败：" + String(err), "error");
  } finally {
    state._saving = false;
    document.body.inert = previousInert;
  }
}

$("btnSetOperator").addEventListener("click", async () => {
  const name = $("setOperatorName").value.trim();
  if (!name) return toast("操作人不能为空", "error");
  try {
    const result = await call("set_operator_name", name);
    state.operatorName = result.operator_name;
    toast(`当前操作人已设为：${state.operatorName}`, "ok");
  } catch (error) {
    toast(String(error), "error");
  }
});

function auditFilters() {
  return {
    date_from: $("auditDateFrom").value,
    date_to: $("auditDateTo").value,
    operator_name: $("auditOperator").value.trim(),
    job_no: $("auditJob").value.trim(),
    source: $("auditSource").value,
    table_name: $("auditTable").value,
    operation: $("auditOperation").value,
  };
}

function auditValue(value) {
  if (value === null || value === undefined) return "—";
  if (typeof value === "object") return JSON.stringify(value, null, 0);
  return String(value);
}

function auditOperationLabel(operation) {
  return { insert: "新增", update: "修改", delete: "删除" }[operation] || operation;
}

function renderAuditEvents(result) {
  state.auditEvents = result.events || [];
  state.auditChain = result.chain || null;
  const chain = state.auditChain;
  const chainBox = $("auditChain");
  const chainOk = chain?.chain_ok ?? chain?.ok;
  if (chainOk && chain?.ok) {
    chainBox.className = "audit-chain ok";
    chainBox.textContent = `审计链完整 · ${chain.checked_events} 次保存 · 基线修订 ${chain.start_revision}`;
  } else if (chainOk) {
    chainBox.className = "audit-chain warning";
    const issue = chain?.business_state_ok === false ? "业务记录校验失败" : "关联数据校验失败";
    chainBox.textContent = `审计记录完整 · ${chain.checked_events} 次保存；${issue}，数据库写入已锁定 · ${chain?.error || "请检查关联数据"}`;
  } else {
    chainBox.className = "audit-chain bad";
    chainBox.textContent = `审计链异常 · ${chain?.error || "无法验证"}`;
  }
  const rows = [];
  for (const event of state.auditEvents) {
    for (const change of event.changes || []) {
      const actionText = (event.actions || []).join("、") || "保存数据库";
      const origin = change.origin === "association_sync" ? " · 关联同步"
        : (change.origin === "system_recompute" ? " · 系统重算" : "");
      rows.push(`<tr>
        <td><b>${esc((event.created_at || "").replace("T", " "))}</b><br><span class="muted">修订 ${esc(event.revision)}</span></td>
        <td><b>${esc(event.operator_name || "unknown")}</b><br><span class="muted">${esc(event.source)} · ${esc(actionText)}</span></td>
        <td><b>${esc(change.table_name)}</b><br><span>${esc(change.job_no || "—")}</span><br><code>${esc(change.record_id)}</code></td>
        <td><span class="audit-op ${esc(change.operation)}">${esc(auditOperationLabel(change.operation))}</span>${origin}<br><b>${esc(change.field_name || "整条记录")}</b></td>
        <td><div class="audit-values"><span>${esc(auditValue(change.old_value))}</span><i>→</i><span>${esc(auditValue(change.new_value))}</span></div></td>
      </tr>`);
    }
  }
  $("auditBody").innerHTML = rows.join("") || '<tr><td colspan="5" class="muted">当前筛选条件下没有审计记录</td></tr>';
  const changes = state.auditEvents.reduce((sum, event) => sum + (event.changes || []).length, 0);
  $("auditSummary").textContent = `返回 ${state.auditEvents.length} 次保存、${changes} 项变更。` +
    (result.truncated ? `匹配共 ${result.total_matched} 次保存，当前显示第 ${(result.offset || 0) + 1}～${(result.offset || 0) + state.auditEvents.length} 次；可翻页查看，导出包含全部匹配记录。` : "") +
    `审计从 ${chain?.started_at?.replace("T", " ") || "启用时"} 开始。`;
}

let auditOffset = 0;
let auditPageFilters = "";
let auditRequest = 0;
async function loadAuditEvents(offset = 0) {
  if (!Number.isInteger(offset)) offset = 0;
  const filters = auditFilters();
  const filterKey = JSON.stringify(filters);
  if (filterKey !== auditPageFilters) offset = 0;
  auditPageFilters = filterKey;
  if (!state.storePath) return;
  const request = ++auditRequest;
  $("btnAuditPrevious").disabled = true;
  $("btnAuditNext").disabled = true;
  if ($("auditTable").options.length === 1 && state.schema) {
    for (const table of [...Object.keys(state.schema), "预警规则", "尾差处理", "报价单", "报价明细"]) {
      $("auditTable").insertAdjacentHTML("beforeend", `<option value="${esc(table)}">${esc(table)}</option>`);
    }
  }
  $("auditBody").innerHTML = '<tr><td colspan="5" class="muted">正在读取并验证审计链…</td></tr>';
  try {
    const result = await call("get_audit_events", filters, 1000, offset);
    if (request !== auditRequest) return;
    auditOffset = result.offset || 0;
    renderAuditEvents(result);
    $("btnAuditPrevious").disabled = auditOffset === 0;
    $("btnAuditNext").disabled = !result.has_more;
  } catch (error) {
    if (request !== auditRequest) return;
    $("auditBody").innerHTML = `<tr><td colspan="5" class="error">${esc(String(error))}</td></tr>`;
  }
}

$("btnAuditRefresh").addEventListener("click", loadAuditEvents);
$("btnAuditPrevious").addEventListener("click", () => loadAuditEvents(Math.max(0, auditOffset - 1000)));
$("btnAuditNext").addEventListener("click", () => loadAuditEvents(auditOffset + 1000));
$("btnAuditExport").addEventListener("click", async () => {
  try {
    const result = await call("export_audit", auditFilters());
    toast(`已导出 ${result.events} 次保存的审计记录`, "ok");
    await call("open_path", result.path);
  } catch (error) {
    toast(String(error), "error");
  }
});

window.openSettingsView = () => {
  document.querySelectorAll("main > .panel").forEach((panel) => panel.classList.add("hidden"));
  $("panel-设置").classList.remove("hidden");
  document.querySelectorAll(".tab, .erp-nav-item").forEach((b) => b.classList.remove("active"));
  document.querySelector('[data-view="设置"]')?.classList.add("active");
  $("setVersion").textContent = "v" + state.version;
  $("setOperatorName").value = state.operatorName || "";
};

$("btnOpenXlsx").addEventListener("click", async () => {
  if (!state.xlsxExists) return toast("请先从数据库导出台账", "error");
  await call("open_path", state.xlsxPath);
});

async function refresh(store) {
  const r = await call("load_state", store);
  applyBackendState(r);
  state.dirty = false;
  resetQuotationWorkspace();
  clearPendingAuditActions();
  renderAll();
  renderRules();
  switchTab("工作台");
  setStatus(r.config_warning || (r.migration
    ? `已从旧 JSON 迁移到本地数据库：${r.store_path}` : "就绪"),
    r.config_warning ? "error" : "");
  if (r.config_warning) toast(r.config_warning, "error");
  if (r.migration) toast("JSON 已无损迁移；原文件保留不动", "ok");
}

async function startLedger() {
  try {
    const r = await call("load_state", null);
    if (window.ledgerStartup) window.ledgerStartup.loaded = performance.now();
    applyBackendState(r);
    state.dirty = false;
    renderAll();
    renderRules();
    switchTab("工作台");
    setStatus(r.config_warning || (r.migration
      ? `已从旧 JSON 迁移到本地数据库：${r.store_path}` : "就绪"),
      r.config_warning ? "error" : "");
    if (r.config_warning) toast(r.config_warning, "error");
    if (r.migration) toast("JSON 已无损迁移；原文件保留不动", "ok");
    $("btnQuoteSeal").classList.toggle("hidden", !r.quotation_seal);
    window.ledgerWebVersion = r.web_version;
    $("webVersion").textContent = "界面 v" + r.web_version;
    $("versionPair").textContent = "网页 " + r.web_version + "  ·  服务 " + r.version;

  } catch (err) {
    $("erpRefreshStatus").textContent = "台账加载失败";
    setStatus("加载失败：" + err, "error");
  }
}

window.addEventListener("beforeunload", (e) => {
  if (!state.dirty && !state.quoteDirty) return;
  e.preventDefault();
  e.returnValue = "";
});

// ========== 报价单：数据库保存、订单字段复用、同客户同型号历史价格 ==========
const QUOTE_FIELD_IDS = {
  quote_no: "quoteNo", revision_label: "quoteRev", quote_date: "quoteDate",
  status: "quoteStatus", customer: "quoteCustomer",
  contact: "quoteContact", customer_address: "quoteCustomerAddress",
  salesperson: "quoteSalesperson", subject: "quoteSubject", currency: "quoteCurrency",
  tax_rate: "quoteTax", price_basis: "quotePriceBasis",
  valid_until: "quoteValidUntil", issuer_name: "quoteIssuerName",
  issuer_address: "quoteIssuerAddress", issuer_contact: "quoteIssuerContact", issuer_key: "quoteIssuerKey",
  warranty: "quoteWarranty", incoterm: "quoteIncoterm", ship_to: "quoteShipTo",
  delivery_terms: "quoteDeliveryTerms", description: "quoteDescription",
  payment_terms: "quotePaymentTerms", payment_language: "quotePaymentLanguage", notes: "quoteNotes",
};

function quoteToday() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
}

function quoteCopy(value) {
  return JSON.parse(JSON.stringify(value || {}));
}

function quoteMoney(value) {
  const number = Number(value) || 0;
  return number.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function quotePriceBasisLabel(priceBasis) {
  const label = priceBasis === "tax_inclusive" ? "含税价" : "未税价";
  return window.I18N?.t(label) || label;
}

function quoteSelectValue(element, value) {
  const text = s(value);
  if (text && ![...element.options].some((option) => option.value === text)) {
    element.add(new Option(text, text));
  }
  element.value = text;
}

function applyIssuerPreset(key) {
  const preset = state.quoteOptions?.issuer_presets?.find((item) => item.key === key);
  if (!preset) return;
  $("quoteIssuerKey").value = preset.key;
  $("quoteIssuerName").value = preset.name;
  $("quoteIssuerAddress").value = preset.address;
  $("quoteIssuerContact").value = preset.contact;
}

function renderQuoteOptions(options, quote = {}) {
  state.quoteOptions = options || state.quoteOptions || {};
  const issuers = state.quoteOptions.issuer_presets || [];
  $("quoteIssuerKey").innerHTML = issuers.map((item) =>
    `<option value="${esc(item.key)}">${esc(item.label || item.name)}</option>`).join("");
  const issuerKey = s(quote.issuer_key) || state.quoteOptions.default_issuer_key || issuers[0]?.key || "";
  quoteSelectValue($("quoteIssuerKey"), issuerKey);
  applyIssuerPreset(issuerKey);
  const warranty = s(quote.warranty ?? state.quoteOptions.default_warranty ?? "");
  $("dlQuoteWarranty").innerHTML = [...new Set([warranty, ...(state.quoteOptions.warranty_options || [])].filter(Boolean))]
    .map((value) => `<option value="${esc(value)}">${esc(value)}</option>`).join("");
  $("quoteWarranty").value = warranty;
  const fillSelect = (id, values) => {
    const current = s(quote.incoterm);
    $(id).innerHTML = [...new Set([current, ...(values || [])].filter(Boolean))]
      .map((value) => `<option value="${esc(value)}">${esc(value)}</option>`).join("");
    quoteSelectValue($(id), current || (values || [])[0] || "");
  };
  fillSelect("quoteIncoterm", state.quoteOptions.incoterm_options);
  renderQuotePaymentPresets(quote);
}

function renderQuotePaymentPresets(quote = state.currentQuotation || {}) {
  const language = $("quotePaymentLanguage")?.value || "zh";
  const options = state.quoteOptions?.payment_options || [];
  $("quotePaymentPreset").innerHTML = '<option value="">手动输入 / 选择历史条款</option>' + options.map((item, index) => {
    const text = language === "en" ? item.description_en : item.description_zh;
    const customer = item.customer ? ` · ${item.customer}` : "";
    return `<option value="${index}">${esc(text || `${item.ratio}% ${item.kind}`)}${esc(customer)}</option>`;
  }).join("");
  $("quotePaymentPreset").value = "";
  const items = quote.payment_items?.length ? quote.payment_items : (state.quotePaymentItems || []);
  const first = options.findIndex((item) => items.length && item.kind === items[0].kind && Number(item.ratio) === Number(items[0].ratio) && Number(item.days) === Number(items[0].days));
  if (first >= 0) $("quotePaymentPreset").value = String(first);
}

async function loadQuoteOptions(customer = $("quoteCustomer")?.value || "", language = $("quotePaymentLanguage")?.value || "zh") {
  try {
    const options = await call("quotation_options", customer, language);
    // Keep values currently being edited when the customer/language changes.
    // Falling back to state.currentQuotation would silently replace unsaved
    // warranty, Incoterm, or issuer edits with the newest preset.
    const draft = {
      ...(state.currentQuotation || {}),
      issuer_key: $("quoteIssuerKey")?.value || state.currentQuotation?.issuer_key || "",
      warranty: $("quoteWarranty")?.value ?? state.currentQuotation?.warranty ?? "",
      incoterm: $("quoteIncoterm")?.value || state.currentQuotation?.incoterm || "",
    };
    renderQuoteOptions(options, draft);
    return options;
  } catch (error) {
    toast(String(error), "error");
    return null;
  }
}
// Legacy endpoint kept for old databases/releases: call("quotation_defaults", jobNo)

function quoteItemRowHtml(item, index) {
  const quantity = item.quantity ?? 1;
  const unitPrice = item.unit_price ?? 0;
  const amount = Number(quantity || 0) * Number(unitPrice || 0);
  return `<tr data-item-id="${esc(item.item_id || newLocalId())}">
    <td class="quote-item-no">${index + 1}</td>
    <td><input data-if="model" list="dlModel" value="${esc(item.model)}" autocomplete="off"></td>
    <td><input data-if="description" value="${esc(item.description)}" autocomplete="off"></td>
    <td><input data-if="quantity" type="number" min="0" step="any" value="${esc(quantity)}"></td>
    <td><input data-if="unit" value="${esc(item.unit || "台")}" autocomplete="off"></td>
    <td><input data-if="unit_price" type="number" min="0" step="any" value="${esc(unitPrice)}"></td>
    <td class="quote-item-amount">${quoteMoney(amount)}</td>
    <td><input data-if="remark" value="${esc(item.remark)}" autocomplete="off"></td>
    <td><div class="quote-item-actions"><button type="button" class="quote-item-history" title="查询同一客户、同一型号的历史报价">历史报价</button><button type="button" class="quote-item-del" title="删除明细">✕</button></div></td>
  </tr>`;
}

function renderQuoteItems(items) {
  const rows = items?.length ? items : [{ quantity: 1, unit: "台", unit_price: 0 }];
  $("quoteItemRows").innerHTML = rows.map(quoteItemRowHtml).join("");
  updateQuoteTotals();
}

function readQuoteItems() {
  return [...document.querySelectorAll("#quoteItemRows tr")].map((row, index) => {
    const get = (field) => row.querySelector(`[data-if="${field}"]`)?.value ?? "";
    return {
      item_id: row.dataset.itemId || "", line_no: index + 1,
      model: get("model").trim(), description: get("description").trim(),
      quantity: Number(get("quantity")), unit: get("unit").trim() || "台",
      unit_price: Number(get("unit_price")), remark: get("remark").trim(),
    };
  });
}

function readQuoteForm() {
  const result = { quote_id: state.currentQuotation?.quote_id || "" };
  for (const [field, id] of Object.entries(QUOTE_FIELD_IDS)) {
    result[field] = $(id).value;
  }
  result.tax_rate = Number(result.tax_rate);
  result.items = readQuoteItems();
  result.payment_items = quoteCopy(state.quotePaymentItems || []);
  return result;
}

function updateQuoteTotals() {
  const roundAmount = (value) => Math.round((Number(value || 0) + Number.EPSILON) * 100) / 100;
  const lineTotals = readQuoteItems().map((item) => roundAmount(
    Number(item.quantity || 0) * Number(item.unit_price || 0)
  ));
  const enteredTotal = roundAmount(lineTotals.reduce((sum, amount) => sum + amount, 0));
  const taxRate = Number($("quoteTax").value) || 0;
  const inclusive = $("quotePriceBasis").value === "tax_inclusive";
  let subtotal, tax, grandTotal;
  if (inclusive) {
    grandTotal = enteredTotal;
    subtotal = taxRate ? roundAmount(grandTotal * 100 / (100 + taxRate)) : grandTotal;
    tax = roundAmount(grandTotal - subtotal);
  } else {
    subtotal = enteredTotal;
    tax = roundAmount(subtotal * taxRate / 100);
    grandTotal = roundAmount(subtotal + tax);
  }
  const priceLabel = inclusive ? "含税单价" : "未税单价";
  $("quotePriceHeader").textContent = window.I18N?.t(priceLabel) || priceLabel;
  $("quoteSubtotal").textContent = quoteMoney(subtotal);
  $("quoteTaxTotal").textContent = quoteMoney(tax);
  $("quoteGrandTotal").textContent = quoteMoney(grandTotal);
  document.querySelectorAll("#quoteItemRows tr").forEach((row) => {
    const index = Number(row.querySelector(".quote-item-no").textContent) - 1;
    row.querySelector(".quote-item-amount").textContent = quoteMoney(lineTotals[index] || 0);
  });
}

function setQuoteDirty(dirty) {
  state.quoteDirty = !!dirty;
  const label = $("quoteEditorState");
  if (state.currentQuotation) {
    label.textContent = dirty ? "有未保存更改" : (state.currentQuotation.quote_id
      ? (state.currentQuotation.updated_at
        ? `已保存 · ${state.currentQuotation.updated_at.replace("T", " ")}` : "已保存")
      : "尚未保存");
    label.classList.toggle("dirty", !!dirty);
  }
  renderCounts();
}

function renderQuotationList() {
  const activeId = state.currentQuotation?.quote_id || "";
  $("quoteList").innerHTML = state.quotations.length ? state.quotations.map((quote) =>
    `<button type="button" class="quote-list-item${quote.quote_id === activeId ? " active" : ""}" data-quote-id="${esc(quote.quote_id)}">
      <span class="quote-list-line"><span class="quote-list-no">${esc(quote.quote_no)}</span><span class="quote-status-pill">${esc(quote.status)}</span></span>
      <span class="quote-list-line"><span class="quote-list-customer">${esc(quote.customer)}</span><span class="quote-list-date">${esc(quote.quote_date)}</span></span>
      <span class="quote-list-subject">${esc(quote.models || quote.subject || "（无型号）")}</span>
      <span class="quote-list-line"><span class="quote-list-total">${esc(quote.currency)} ${quoteMoney(quote.grand_total)}</span><span class="quote-list-meta">${esc(quote.item_count)} 项</span></span>
    </button>`
  ).join("") : '<div class="quote-list-empty">没有符合条件的报价单。<br>点击“新建”开始制作。</div>';
}

async function loadQuotations(search = "") {
  if (!state.storePath) return;
  const request = (state._quoteListRequest || 0) + 1;
  state._quoteListRequest = request;
  try {
    const quotations = await call("list_quotations", search);
    if (request !== state._quoteListRequest) return;
    state.quotations = quotations;
    renderQuotationList();
  } catch (error) {
    if (request !== state._quoteListRequest) return;
    $("quoteList").innerHTML = `<div class="quote-list-empty">读取失败：${esc(String(error))}</div>`;
  }
}

function resetQuotationWorkspace() {
  state.quotations = [];
  state.currentQuotation = null;
  state.quoteDirty = false;
  state.quotePaymentItems = [];
  state._quoteListRequest = (state._quoteListRequest || 0) + 1;
  $("quoteSearch").value = "";
  $("quoteList").innerHTML = '<div class="quote-list-empty">正在读取…</div>';
  $("quoteEditor").classList.add("hidden");
  $("quoteEmpty").classList.remove("hidden");
}

function applyQuotationToForm(quotation, dirty = false) {
  const quote = quoteCopy(quotation);
  quote.items ||= [];
  quote.payment_items ||= [];
  state.currentQuotation = quote;
  state.quotePaymentItems = quoteCopy(quote.payment_items);
  buildNocDatalists();
  renderQuoteOptions(state.quoteOptions || {}, quote);
  for (const [field, id] of Object.entries(QUOTE_FIELD_IDS)) {
    const element = $(id);
    if (["issuer_key", "issuer_name", "issuer_address", "issuer_contact"].includes(field)
        && !s(quote[field])) continue;
    const value = quote[field] ?? (field === "tax_rate" ? 13
      : field === "price_basis" ? "tax_exclusive" : "");
    if (element.tagName === "SELECT") quoteSelectValue(element, value);
    else if (element.type === "date") setDateInputValue(element, value);
    else element.value = value;
  }
  renderQuoteItems(quote.items);
  renderQuotePaymentPresets(quote);
  $("quoteEmpty").classList.add("hidden");
  $("quoteEditor").classList.remove("hidden");
  $("quoteEditorTitle").textContent = quote.quote_no || "新报价单";
  setQuoteDirty(dirty);
  renderQuotationList();
}

async function newQuotation() {
  if (state.quoteDirty && !confirm("当前报价有未保存更改，确定放弃并新建吗？")) return;
  const quoteDate = quoteToday();
  try {
    const quoteNo = await call("suggest_quotation_number", quoteDate);
    const options = await loadQuoteOptions();
    applyQuotationToForm({
      quote_no: quoteNo, revision_label: "1.0", quote_date: quoteDate,
      status: "草稿", currency: "RMB", tax_rate: 13, price_basis: "tax_exclusive",
      issuer_key: options?.default_issuer_key || "beijing",
      warranty: options?.default_warranty || "设备验收后12个月或设备到货后15个月",
      incoterm: options?.default_incoterm || "CIP",
      payment_language: options?.default_payment_language || "zh",
      items: [{ quantity: 1, unit: "台", unit_price: 0 }],
    }, false);
  } catch (error) {
    toast(String(error), "error");
  }
}

async function openQuotation(quoteId) {
  if (!quoteId || quoteId === state.currentQuotation?.quote_id) return;
  if (state.quoteDirty && !confirm("当前报价有未保存更改，确定放弃并打开另一份报价吗？")) return;
  try {
    const quote = await call("get_quotation", quoteId);
    await loadQuoteOptions(quote.customer, quote.payment_language);
    applyQuotationToForm(quote, false);
  } catch (error) {
    toast(String(error), "error");
  }
}

async function saveQuotation(silent = false) {
  if (!state.currentQuotation || state._quoteSaving || state._saving) return false;
  const current = state.currentQuotation;
  const storePath = state.storePath;
  const snapshot = quoteCopy(readQuoteForm());
  state._quoteSaving = true;
  $("btnQuoteSave").disabled = true;
  try {
    if (!silent) setStatus("正在校验并保存报价单…");
    const result = await call("save_quotation", snapshot);
    if (state.storePath !== storePath) return false;
    applyBackendState(result);
    if (state.currentQuotation !== current) {
      await loadQuotations($("quoteSearch").value.trim());
      return false;
    }
    const changed = JSON.stringify(readQuoteForm()) !== JSON.stringify(snapshot);
    if (changed) {
      // Accept the saved identity without replacing input entered after submission.
      state.currentQuotation = quoteCopy(result.quotation);
      setQuoteDirty(true);
    } else {
      applyQuotationToForm(result.quotation, false);
    }
    const saved = state.currentQuotation;
    await loadQuotations($("quoteSearch").value.trim());
    if (state.currentQuotation !== saved) return false;
    const notice = state.quoteDirty ? "；后续修改已保留，请再次保存" : "";
    setStatus(`报价单已保存：${result.quotation.quote_no}（数据库修订 ${result.revision}）${notice}`);
    if (!silent) toast(`本次提交已保存并写入审计记录${notice}`, "ok");
    return !state.quoteDirty;
  } catch (error) {
    setStatus(String(error), "error");
    toast(String(error), "error");
    return false;
  } finally {
    state._quoteSaving = false;
    $("btnQuoteSave").disabled = false;
  }
}

const sealDialog = $("sealDialog");
let sealSequence = 0, sealTimer, sealTicket, sealQuote, sealFont, sealBusy = false;
function sealValues() {
  return {
    name: $("sealName").value.trim(), department: $("sealDept").value.trim(),
    date: $("sealDate").value, position: $("sealPosition").value, shape: $("sealShape").value,
    show_date: $("sealShowDate").checked, show_dept: $("sealShowDept").checked,
    diameter_mm: Number($("sealSize").value), line_width_mm: Number($("sealLine").value) * 10,
    double_circle: $("sealDouble").checked, bold: $("sealBold").checked, italic: $("sealItalic").checked,
    era: $("sealEra").value, dpi: Number($("sealDpi").value), font: sealFont,
    color: $("sealColor").value.slice(1).match(/../g).map(hex => parseInt(hex,16))
  };
}
function populateSeal(profile) {
  $("sealName").value = profile.name || "";
  $("sealDept").value = profile.department || "";
  $("sealDate").value = profile.date || sealQuote.quote_date || quoteToday();
  $("sealShowDate").checked = profile.show_date !== false;
  $("sealShowDept").checked = profile.show_dept !== false;
  $("sealDouble").checked = profile.double_circle !== false;
  $("sealShape").value = profile.shape || "circle";
  $("sealSize").value = profile.diameter_mm || 15;
  $("sealLine").value = (profile.line_width_mm || 2) / 10;
  $("sealEra").value = profile.era || "西暦";
  $("sealDpi").value = profile.dpi || 600;
  $("sealColor").value = "#" + (profile.color || [192,0,0]).map(n => n.toString(16).padStart(2,"0")).join("");
  $("sealBold").checked = !!profile.bold;
  $("sealItalic").checked = !!profile.italic;
  sealFont = profile.font || "";
  refreshSeal();
}
function refreshSeal() {
  const seq = ++sealSequence;
  clearTimeout(sealTimer);
  sealTicket = null;
  $("sealConfirm").disabled = true;
  $("sealImage").hidden = true;
  const values = sealValues();
  $("sealDept").disabled = !values.show_dept;
  $("sealEra").disabled = $("sealDate").disabled = !values.show_date;
  $("sealPlacement").textContent = $("sealPosition").selectedOptions[0].textContent + " · " + values.diameter_mm + " mm";
  $("sealInfo").textContent = "正在生成预览…";
  sealTimer = setTimeout(async () => {
    try {
      const result = await call("preview_quotation_seal", sealQuote.quote_id, sealQuote.updated_at, values);
      if (seq !== sealSequence) return;
      const img = $("sealImage");
      img.src = "data:image/png;base64," + result.png;
      await img.decode();
      if (seq !== sealSequence) return;
      img.hidden = false;
      sealTicket = result.ticket;
      $("sealInfo").textContent = values.show_date && values.date !== sealQuote.quote_date ? "印章日期与报价日期不同" : "";
      $("sealConfirm").disabled = false;
    } catch(err) {
      if (seq === sealSequence) $("sealInfo").textContent = String(err);
    }
  }, 180);
}
$("sealFields").addEventListener("input", refreshSeal);
$("sealImport").onclick = async () => {
  const seq = sealSequence;
  try {
    const profile = await call("seal_profile");
    if (seq === sealSequence) populateSeal(profile);
  } catch(err) {
    if (seq === sealSequence) $("sealInfo").textContent = String(err);
  }
};
$("sealCancel").onclick = () => sealDialog.close();
sealDialog.oncancel = e => { if (sealBusy) e.preventDefault(); };
sealDialog.onclose = () => {
  ++sealSequence;
  clearTimeout(sealTimer);
  sealTicket = sealQuote = null;
  $("sealImage").removeAttribute("src");
};
$("sealConfirm").onclick = async () => {
  if (!sealTicket || sealBusy) return;
  if (state.quoteDirty || sealQuote !== state.currentQuotation) {
    $("sealInfo").textContent = "报价已变更，请关闭后重新预览";
    return;
  }
  sealBusy = true;
  $("sealConfirm").disabled = $("sealImport").disabled = $("sealCancel").disabled = $("sealFields").disabled = true;
  try {
    await finishQuoteExport(sealQuote.quote_id, sealTicket);
    sealDialog.close();
  } catch(err) {
    $("sealInfo").textContent = String(err);
    $("sealConfirm").disabled = false;
  } finally {
    sealBusy = false;
    $("sealImport").disabled = $("sealCancel").disabled = $("sealFields").disabled = false;
  }
};
async function finishQuoteExport(id, ticket) {
  setStatus("正在生成标准报价单 XLSX…");
  const result = await call("export_quotation", id, ...(ticket ? [ticket] : []));
  setStatus(`报价单已导出：${result.path}${result.notice ? "；" + result.notice : ""}`);
  toast(result.notice || (ticket ? "已生成盖章报价单" : "报价单已导出到 Downloads/报价单"), "ok");
  await call("open_path", result.path);
}

async function exportQuotation(withSeal = false) {
  if (!state.currentQuotation) return;
  if (state.quoteDirty || !state.currentQuotation.quote_id) {
    if (!confirm("导出只使用数据库中的已保存版本。是否先保存当前报价再导出？")) return;
    if (!await saveQuotation(true)) return;
  }
  if (withSeal) {
    sealQuote = state.currentQuotation;
    $("sealSummary").textContent = [sealQuote.quote_no, sealQuote.customer, sealQuote.issuer_name].filter(Boolean).join(" · ");
    $("sealPosition").value = "signature";
    $("sealFields").querySelector("details").open = false;
    populateSeal({name: sealQuote.salesperson, department: "营业部"});
    sealDialog.showModal();
    return;
  }
  try {
    await finishQuoteExport(state.currentQuotation.quote_id);
  } catch (error) {
    setStatus(String(error), "error");
    toast(String(error), "error");
  }
}

async function showQuoteHistory(row) {
  const customer = $("quoteCustomer").value.trim();
  const model = row.querySelector('[data-if="model"]').value.trim();
  if (!model) {
    toast("请先填写该行型号", "error");
    return;
  }
  try {
    const history = await call(
      "quotation_history", customer, model, state.currentQuotation?.quote_id || null
    );
    $("quoteHistoryTitle").textContent = `${customer ? customer + " · " : ""}${model} · 历史报价`;
    $("quoteHistorySummary").textContent = history.length
      ? `共找到 ${history.length} 条已保存明细；当前正在编辑的报价不计入历史。`
      : "没有找到同一客户、同一型号的历史报价。";
    $("quoteHistoryBody").innerHTML = history.length ? history.map((item) => `<tr>
      <td>${esc(item.quote_date)}</td><td>${esc(item.quote_no)}</td><td>${esc(item.status)}</td>
      <td>${esc(item.customer || "—")}</td><td>${esc(item.quantity)} ${esc(item.unit)}</td>
      <td>${esc(item.currency)}</td><td>${quotePriceBasisLabel(item.price_basis)}</td>
      <td>${quoteMoney(item.unit_price)}</td><td>${quoteMoney(item.amount)}</td>
    </tr>`).join("") : '<tr><td colspan="9" class="muted">暂无历史记录</td></tr>';
    $("quoteHistoryModal").classList.remove("hidden");
  } catch (error) {
    toast(String(error), "error");
  }
}

function closeQuoteHistory() {
  $("quoteHistoryModal").classList.add("hidden");
}

$("btnQuoteNew").addEventListener("click", newQuotation);
$("btnQuoteEmptyNew").addEventListener("click", newQuotation);
$("btnQuoteSave").addEventListener("click", () => saveQuotation(false));
$("btnQuoteExport").addEventListener("click", () => exportQuotation());
$("btnQuoteSeal").addEventListener("click", () => exportQuotation(true));
$("btnQuoteDelete").addEventListener("click", async () => {
  if (state._quoteSaving) return toast("正在保存报价单，请稍后再删除", "error");
  if (!state.currentQuotation?.quote_id) return toast("当前报价尚未保存，无需删除", "error");
  if (!confirm(`确定删除报价 ${state.currentQuotation.quote_no}？删除会写入审计记录。`)) return;
  try {
    const result = await call("delete_quotation", state.currentQuotation.quote_id);
    applyBackendState(result);
    resetQuotationWorkspace();
    await loadQuotations($("quoteSearch").value.trim());
    setStatus(`报价已删除（数据库修订 ${result.revision}）`);
    toast("报价已删除并写入审计记录", "ok");
  } catch (error) { toast(String(error), "error"); }
});
$("btnQuoteTemplate").addEventListener("click", async () => {
  if (!state.currentQuotation) return toast("请先打开一份已保存报价作为模板", "error");
  if (state.quoteDirty && !confirm("当前报价有未保存更改，确定从当前内容复制模板吗？")) return;
  const current = state.currentQuotation;
  const quoteDate = quoteToday();
  try {
    const quoteNo = await call("suggest_quotation_number", quoteDate);
    if (state.currentQuotation !== current) return;
    const clone = readQuoteForm();
    clone.quote_id = "";
    clone.source_job_no = "";
    clone.items = clone.items.map((item) => ({ ...item, item_id: newLocalId() }));
    clone.payment_items = clone.payment_items.map((item) => ({ ...item, payment_item_id: newLocalId() }));
    clone.quote_no = quoteNo;
    clone.quote_date = quoteDate;
    clone.valid_until = "";
    clone.delivery_terms = "";
    applyQuotationToForm(clone, true);
    toast("已复制模板；报价编号、日期、有效期和交货期已清空/重置", "ok");
  } catch (error) {
    toast(String(error), "error");
  }
});
$("btnQuoteAddItem").addEventListener("click", () => {
  const items = readQuoteItems();
  items.push({ quantity: 1, unit: "台", unit_price: 0 });
  renderQuoteItems(items);
  setQuoteDirty(true);
  $("quoteItemRows").lastElementChild?.querySelector('[data-if="model"]')?.focus();
});
$("quoteList").addEventListener("click", (event) => {
  const item = event.target.closest(".quote-list-item");
  if (item) openQuotation(item.dataset.quoteId);
});
let _quoteSearchTimer = null;
$("quoteSearch").addEventListener("input", (event) => {
  clearTimeout(_quoteSearchTimer);
  _quoteSearchTimer = setTimeout(() => loadQuotations(event.target.value.trim()), 180);
});
$("quoteEditor").addEventListener("input", (event) => {
  if (!event.target.matches("[data-qf], [data-if]")) return;
  setQuoteDirty(true);
  if (event.target.dataset.if || event.target.id === "quoteTax") updateQuoteTotals();
  if (event.target.id === "quoteNo") $("quoteEditorTitle").textContent = event.target.value || "新报价单";
});
$("quoteEditor").addEventListener("change", (event) => {
  if (event.target.id === "quoteIssuerKey") {
    applyIssuerPreset(event.target.value);
    setQuoteDirty(true);
  } else if (event.target.id === "quotePaymentPreset") {
    const option = state.quoteOptions?.payment_options?.[Number(event.target.value)];
    if (option) {
      state.quotePaymentItems = (option.items?.length ? option.items : [option]).map((item, index) => ({
        ...item, payment_item_id: item.payment_item_id || newLocalId(), line_no: index + 1,
      }));
      $("quotePaymentTerms").value = $("quotePaymentLanguage").value === "en" ? option.description_en : option.description_zh;
      setQuoteDirty(true);
    }
  } else if (event.target.id === "quotePaymentLanguage") {
    renderQuotePaymentPresets(state.currentQuotation || {});
    const item = state.quotePaymentItems?.[0];
    if (item) $("quotePaymentTerms").value = event.target.value === "en" ? item.description_en : item.description_zh;
    setQuoteDirty(true);
  } else if (event.target.id === "quoteCustomer") {
    loadQuoteOptions(event.target.value, $("quotePaymentLanguage").value);
    setQuoteDirty(true);
  } else if (event.target.matches("[data-qf], [data-if]")) {
    setQuoteDirty(true);
    updateQuoteTotals();
  }
});
$("quoteItemRows").addEventListener("click", (event) => {
  const row = event.target.closest("tr");
  if (!row) return;
  if (event.target.closest(".quote-item-history")) {
    showQuoteHistory(row);
    return;
  }
  if (event.target.closest(".quote-item-del")) {
    if (document.querySelectorAll("#quoteItemRows tr").length === 1) {
      toast("报价单至少保留一条明细", "error");
      return;
    }
    row.remove();
    document.querySelectorAll("#quoteItemRows .quote-item-no").forEach(
      (cell, index) => { cell.textContent = index + 1; }
    );
    setQuoteDirty(true);
    updateQuoteTotals();
  }
});
$("quoteHistoryClose").addEventListener("click", closeQuoteHistory);
$("quoteHistoryOk").addEventListener("click", closeQuoteHistory);
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !$("quoteHistoryModal").classList.contains("hidden")) closeQuoteHistory();
});

// ========== 各业务表独立录入 modal ==========
const ENTRY_TITLES = {
  "合同订单": "编辑订单",
  "付款条件": "录入付款条件",
  "设备台账": "新增或修改设备",
  "发货批次": "新增发货批次",
  "开票记录": "新增开票记录",
  "回款记录": "新增回款记录",
};

function customerForJob(job) {
  return s(state.data["合同订单"].find((row) => s(row["JOB No"]) === s(job))?.["客户"]);
}

function entryJobOptions(selected) {
  const contracts = [...state.data["合同订单"]].sort((a, b) =>
    s(a["JOB No"]).localeCompare(s(b["JOB No"]), "zh"));
  return '<option value="">请选择 JOB No…</option>' + contracts.map((row) => {
    const job = s(row["JOB No"]), customer = s(row["客户"]);
    return `<option value="${esc(job)}" ${job === selected ? "selected" : ""}>${esc(job)}${customer ? " · " + esc(customer) : ""}</option>`;
  }).join("");
}

function entrySchemaOptions(table, field, selected, blankLabel = "请选择…") {
  const spec = fieldsOf(table).find((item) => item.name === field);
  const options = spec?.options || [];
  return `<option value="">${esc(blankLabel)}</option>` + options.filter(Boolean).map((value) =>
    `<option value="${esc(value)}" ${s(value) === s(selected) ? "selected" : ""}>${esc(value)}</option>`
  ).join("");
}

function entryJobSection(job, title = "① 关联订单") {
  return `<div class="entry-section">
    <h4>${esc(title)}</h4>
    <div class="entry-grid">
      <label>JOB No<select id="entryJob" ${state._entry?.returnToOrder ? "disabled" : ""}>${entryJobOptions(job)}</select></label>
      <label>客户（自动带入）<input id="entryCustomer" readonly value="${esc(customerForJob(job))}" placeholder="选择 JOB 后自动显示"></label>
    </div>
  </div>`;
}

function entryPaymentTermRow(rec = {}) {
  const rid = s(rec["记录ID"]);
  return `<tr data-rid="${esc(rid)}">
    <td><select class="et-kind">${entrySchemaOptions("付款条件", "款类", rec["款类"], "选择款类")}</select></td>
    <td><input class="et-ratio" type="number" min="0" max="100" step="any" value="${esc(val(rec, "比例%"))}"></td>
    <td><input class="et-days" type="number" min="0" step="1" value="${esc(val(rec, "账期天数"))}"></td>
    <td><select class="et-trigger">${entrySchemaOptions("付款条件", "触发条件", rec["触发条件"], "选择触发条件")}</select></td>
    <td><input class="et-desc" value="${esc(val(rec, "说明"))}" placeholder="条款说明"></td>
    <td class="entry-term-del"><button type="button" data-entry-act="del-term" title="删除本条">✕</button></td>
  </tr>`;
}

function renderContractEntry() {
  const record = state.data["合同订单"].find((row) => s(row["记录ID"]) === state._entry.recordId);
  const lists = { "客户": "dlCustomer", "担当者": "dlAssist", "发货方式": "dlShipMethod", "发货地点": "dlShipFrom", "送货地点": "dlShipTo" };
  const fields = fieldsOf("合同订单").map((field) => {
    const value = val(record, field.name);
    const attrs = `data-contract-field="${esc(field.name)}" ${field.derived ? "readonly" : ""}`;
    const input = GRID_WRAP_FIELDS.has(field.name)
      ? `<textarea ${attrs} rows="2">${esc(value)}</textarea>`
      : `<input ${attrs} type="${field.type === "date" ? "date" : "text"}" value="${esc(value)}" ${lists[field.name] ? `list="${lists[field.name]}"` : ""}>`;
    return `<label ${GRID_WRAP_FIELDS.has(field.name) ? 'class="full"' : ""}>${esc(field.name)}${field.derived ? "（自动）" : ""}${input}</label>`;
  }).join("");
  return `<div class="entry-section"><h4>订单头</h4><div class="entry-grid">${fields}</div>
    <p class="entry-help">修改 JOB No 会同步五张子表；设备型号、总台数和付款条件由明细自动汇总。付款条款请在订单详情的“付款条件”中修改。</p></div>`;
}

function commitContractEntry() {
  const index = state.data["合同订单"].findIndex((row) => s(row["记录ID"]) === state._entry.recordId);
  if (index < 0) return showEntryErrors(["订单已不存在，请重新选择"]);
  const record = state.data["合同订单"][index], draft = {}, errors = [];
  for (const input of document.querySelectorAll("#entryBody [data-contract-field]:not([readonly])")) {
    const name = input.dataset.contractField;
    const field = fieldsOf("合同订单").find((item) => item.name === name);
    if (!field || field.derived) continue;
    if (field.type === "date") {
      const parsed = parseDateInput(input.value);
      if (!parsed.ok) errors.push(`${name} 格式无效，请输入 YYYYMMDD 或使用日历选择。`);
      draft[name] = parsed.value;
    } else draft[name] = input.value.trim();
  }
  const job = s(draft["JOB No"]);
  const error = jobNoError(job);
  if (error) errors.push(error);
  else if (state.data["合同订单"].some((row) => row !== record && s(row["JOB No"]) === job)) errors.push("JOB No 已存在：" + job);
  if (!draft["客户"]) errors.push("客户不能为空");
  if (errors.length) return showEntryErrors(errors);
  for (const [name, value] of Object.entries(draft)) {
    if (s(record[name]) !== value) updateRec("合同订单", index, name, value, true);
  }
  finishEntryCommit("合同订单", job, 1, `已更新订单 ${job}；请保存数据库`, index);
}

function renderPaymentTermsEntry(job) {
  const existing = job ? state.data["付款条件"].filter((row) => s(row["JOB No"]) === job) : [];
  const rows = existing.length ? existing : [{}];
  return entryJobSection(job) + `<div class="entry-section">
    <h4><span>② 完整付款条款</span><span>
      <button type="button" class="noc-mini" data-entry-act="add-term">＋ 添加条款</button>
      <button type="button" class="noc-mini" data-entry-template="A">A模板</button>
      <button type="button" class="noc-mini" data-entry-template="B">B模板</button>
      <button type="button" class="noc-mini" data-entry-template="C">C模板</button>
    </span></h4>
    ${job ? `<table class="entry-term-table"><thead><tr><th style="width:110px">款类</th><th style="width:72px">比例%</th><th style="width:80px">账期天数</th><th style="width:135px">触发条件</th><th>说明</th><th style="width:36px"></th></tr></thead><tbody id="entryTermRows">${rows.map(entryPaymentTermRow).join("")}</tbody></table>
      <div id="entryTermSummary" class="entry-help"></div>`
      : '<div class="entry-list-empty">请先选择 JOB No，再录入该订单的完整付款条件。</div>'}
    <p class="entry-help">提交会用这里的条款替换该 JOB 当前全部付款条件；合计必须为 100%。已被开票或回款引用的款类会受到关联保护。</p>
  </div>`;
}

function deviceEntryOptions(job, selectedId) {
  const rows = state.data["设备台账"].filter((row) => s(row["JOB No"]) === job);
  return '<option value="">新增设备</option>' + rows.map((row, index) => {
    const rid = s(row["记录ID"]);
    const label = `${s(row["製造番号"]) || `待编号 ${index + 1}`} · ${s(row["设备型号"]) || "无型号"} · 批次 ${s(row["发货批次"]) || "—"} · 机番 ${s(row["機番"]) || "—"}`;
    return `<option value="${esc(rid)}" ${rid === selectedId ? "selected" : ""}>${esc(label)}</option>`;
  }).join("");
}

function renderDeviceEntry(job) {
  const targetId = s(state._entry.deviceTargetId);
  const target = state.data["设备台账"].find((row) =>
    s(row["JOB No"]) === job && s(row["记录ID"]) === targetId) || {};
  const batches = state.data["发货批次"].filter((row) => s(row["JOB No"]) === job);
  const batchOptions = '<option value="">请选择该 JOB 的批次…</option>' + batches.map((row) => {
    const batch = s(row["发货批次"]);
    return `<option value="${esc(batch)}" ${batch === s(target["发货批次"]) ? "selected" : ""}>${esc(batch)}${s(row["出荷日"]) ? " · " + esc(s(row["出荷日"])) : ""}</option>`;
  }).join("");
  return entryJobSection(job) + `<div class="entry-section">
    <h4>② 选择已有设备或新增设备</h4>
    ${job ? `<div class="entry-grid">
      <label class="full">操作设备<select id="entryDeviceTarget">${deviceEntryOptions(job, targetId)}</select></label>
      <label>PO No<input id="entryPo" list="dlPo" autocomplete="off" value="${esc(val(target, "PO No"))}"></label>
      <label>设备型号<input id="entryModel" list="dlModel" autocomplete="off" value="${esc(val(target, "设备型号"))}"></label>
      <label>製造番号<input id="entrySerial" autocomplete="off" value="${esc(val(target, "製造番号"))}" placeholder="未知时可稍后补录"></label>
      <label>機番<input id="entryMachine" autocomplete="off" value="${esc(val(target, "機番"))}"></label>
      <label>未税单价<input id="entryPrice" type="number" step="any" min="0" value="${esc(val(target, "未税单价"))}"></label>
      <label>是否无偿<select id="entryFree">${entrySchemaOptions("设备台账", "是否无偿", s(target["是否无偿"]) || "否", "请选择")}</select></label>
    </div>` : '<div class="entry-list-empty">请先选择 JOB No。</div>'}
  </div>
  <div class="entry-section">
    <h4>③ 发货与验收</h4>
    ${job ? `<div class="entry-grid three">
      <label>发货批次<select id="entryBatch">${batchOptions}</select></label>
      <label>送货单回收<select id="entryReceipt">${entrySchemaOptions("设备台账", "送货单回收", target["送货单回收"], "未回收")}</select></label>
      <label>质保期<input id="entryWarranty" value="${esc(val(target, "质保期"))}" placeholder="如 12个月"></label>
      <label>质保开始日<input id="entryWarrantyStart" type="date" value="${esc(val(target, "质保开始日"))}"></label>
      <label>质保结束日<input id="entryWarrantyEnd" type="date" value="${esc(val(target, "质保结束日"))}"></label>
      <label class="full">备注<textarea id="entryNote" rows="2">${esc(val(target, "备注"))}</textarea></label>
    </div>
    ${batches.length ? '<p class="entry-help">批次列表严格限定为当前 JOB；验收状态由质保开始日自动计算。</p>' : '<div class="entry-warning">该 JOB 尚无发货批次。请先到“发货批次”页新增批次，设备不能引用其他 JOB 的批次。</div>'}` : '<div class="entry-list-empty">选择 JOB 后显示该订单的批次。</div>'}
  </div>`;
}

function renderShipmentDevices(job) {
  const devices = state.data["设备台账"].filter((row) => s(row["JOB No"]) === job);
  if (!devices.length) return '<div class="entry-list-empty">该 JOB 暂无设备；可以先建立空批次，再通过“录入设备”选择该批次。</div>';
  return `<div class="entry-list">${devices.map((row) => `<label class="entry-device-option">
    <input type="checkbox" class="entry-ship-device" value="${esc(s(row["记录ID"]))}">
    <span class="serial">${esc(s(row["製造番号"]) || "（待编号设备）")}</span>
    <span>${esc(s(row["设备型号"]) || "—")}</span>
    <span class="meta">当前批次 ${esc(s(row["发货批次"]) || "—")} · 机番 ${esc(s(row["機番"]) || "—")}</span>
  </label>`).join("")}</div>`;
}

function renderShipmentEntry(job) {
  return entryJobSection(job) + `<div class="entry-section">
    <h4>② 批次信息</h4>
    ${job ? `<div class="entry-grid">
      <label>发货批次名<input id="entryShipmentName" autocomplete="off" placeholder="如 2"></label>
      <label>出荷日<input id="entryShipmentDate" type="date"></label>
    </div>` : '<div class="entry-list-empty">请先选择 JOB No。</div>'}
  </div><div class="entry-section">
    <h4>③ 将现有设备移入本批次（可选）</h4>
    ${job ? renderShipmentDevices(job) : '<div class="entry-list-empty">选择 JOB 后仅显示该订单的设备。</div>'}
    <p class="entry-help">列表不会出现其他 JOB 的设备。未勾选设备时仍可先建立空批次，之后在“录入设备”中引用。</p>
  </div>`;
}

function paymentKindsForJob(job) {
  const kinds = [...new Set(state.data["付款条件"]
    .filter((row) => s(row["JOB No"]) === job && s(row["款类"]))
    .map((row) => s(row["款类"])))];
  return kinds.length ? kinds : ["预付款", "发货款", "到货款", "验收款", "质保款"];
}

const arOverrideRule = "应收逾期调整";
const arAdjustedStatus = "⑤手动不逾期";

function receivableKey(row) {
  return { job: row["JOB No"], batch: row["批次"], kind: row["款类"], due: row["预定回收日期"] };
}

function receivableOverrides() {
  const entries = state.rules[arOverrideRule];
  return Array.isArray(entries) ? entries.filter((entry) => entry && typeof entry === "object") : [];
}

function sameReceivable(left, right) {
  return ["job", "batch", "kind", "due"].every((field) => left[field] === right[field]);
}

async function loadEntryReceivables(entry, job) {
  const select = $("entryOverdueRow");
  if (!select || !job) return;
  const adjustments = $("entryOverdueAdjustment");
  adjustments.disabled = true;
  entry.overdueRows = [];
  try {
    const rows = await call("get_unpaid_rows", state.data, state.rules);
    if (state._entry !== entry || $("entryOverdueRow") !== select) return;
    entry.overdueRows = rows.filter((row) => row["JOB No"] === job &&
      ["①已逾期", arAdjustedStatus].includes(row["预警等级"]) && row["未回收金额"] > 0);
    select.replaceChildren(new Option(entry.overdueRows.length ? "请选择应收…" : "该 JOB 暂无可调整的应收", ""));
    const currency = state.data["合同订单"].find((row) => row["JOB No"] === job)?.["币种"] || "RMB";
    entry.overdueRows.forEach((row, i) => {
      const label = [row["批次"], row["款类"], row["预定回收日期"],
        currency + " " + Number(row["未回收金额"]).toFixed(2), row["预警等级"].slice(1)].join(" · ");
      select.add(new Option(label, String(i)));
    });
    adjustments.disabled = !entry.overdueRows.length;
  } catch (error) {
    if (state._entry === entry && $("entryOverdueRow") === select) {
      select.replaceChildren(new Option("无法读取应收", ""));
      toast(String(error), "error");
    }
  }
}

function selectEntryReceivable() {
  const index = $("entryOverdueRow").value;
  const row = index === "" ? null : state._entry?.overdueRows?.[Number(index)];
  const adjusted = row?.["预警等级"] === arAdjustedStatus;
  const reason = $("entryOverdueReason");
  const override = row && receivableOverrides().find((item) => sameReceivable(item, receivableKey(row)));
  reason.value = override?.reason || "";
  reason.disabled = !row || adjusted;
  const button = $("entryOverdueApply");
  button.disabled = !row;
  button.textContent = adjusted ? "恢复自动判定" : "标记为不逾期";
}

async function applyEntryReceivableAdjustment() {
  const entry = state._entry;
  const index = $("entryOverdueRow").value;
  const row = index === "" ? null : entry?.overdueRows?.[Number(index)];
  if (!row) return;
  const key = receivableKey(row);
  const adjusted = row["预警等级"] === arAdjustedStatus;
  const reason = $("entryOverdueReason").value.trim();
  if (!adjusted && !reason) {
    $("entryOverdueReason").focus();
    return showEntryErrors(["请填写手动标记不逾期的理由"]);
  }
  const overrides = receivableOverrides().filter((item) => !sameReceivable(item, key));
  if (!adjusted) overrides.push({ ...key, cents: Math.round(row["未回收金额"] * 100), reason });
  state.rules = { ...state.rules, [arOverrideRule]: overrides };
  state.dirty = true;
  markAuditAction(adjusted ? "restore_receivable_overdue" : "adjust_receivable_overdue");
  renderCounts();
  $("entryErrors").classList.add("hidden");
  $("entryOverdueApply").disabled = true;
  $("entryOverdueReason").value = "";
  $("entryOverdueReason").disabled = true;
  toast(adjusted ? "已恢复自动判定，请保存数据库" : "已标记为不逾期，请保存数据库", "ok");
  await loadEntryReceivables(entry, entry.job);
}

function renderTransactionEntry(table, job) {
  const draft = state._entry.draft;
  draft["JOB No"] = job;
  draft["客户"] = customerForJob(job);
  const isInvoice = table === "开票记录";
  const kinds = paymentKindsForJob(job);
  const termsConfigured = state.data["付款条件"].some((row) => s(row["JOB No"]) === job && s(row["款类"]));
  const kindOptions = '<option value="">请选择款类…</option>' + kinds.map((kind) =>
    `<option value="${esc(kind)}" ${kind === s(draft["款类"]) ? "selected" : ""}>${esc(kind)}</option>`).join("");
  const dateField = isInvoice ? "开票日" : "回款日";
  return entryJobSection(job) + `<div class="entry-section">
    <h4>② ${isInvoice ? "开票" : "回款"}信息</h4>
    ${job && !termsConfigured ? '<p class="muted">付款条件未配置：可先录入真实款项，比例与应收日期仍待确认。</p>' : ''}
    ${job ? `<div class="entry-grid three">
      <label>款类<select id="entryKind" ${kinds.length ? "" : "disabled"}>${kindOptions}</select></label>
      <label>${dateField}<input id="entryTransactionDate" type="date" value="${esc(val(draft, dateField))}"></label>
      <label>含税金额<input id="entryAmount" type="number" min="0" step="any" value="${esc(val(draft, "含税金额"))}" placeholder="手工输入金额"></label>
      ${isInvoice ? `<label>状态<input value="已开" readonly></label><label>账期天数<input id="entryInvoiceDays" type="number" min="0" step="1" value="${esc(val(draft, "账期天数"))}"></label>` : ""}
    </div>
    ${kinds.length ? '<p class="entry-help">款类只读取当前 JOB 的付款条件，不会混入其他订单。</p>' : '<div class="entry-warning">该 JOB 尚未录入有效付款条件。请先在订单中心的“付款条件”中录入完整条款后再新增本记录。</div>'}` : '<div class="entry-list-empty">请先选择 JOB No。</div>'}
  </div><div class="entry-section">
    <h4>③ 覆盖范围</h4>
    <div class="entry-coverage-actions">
      <div id="entryCoverageSummary" class="entry-coverage-summary">尚未选择覆盖范围</div>
      <button type="button" data-entry-coverage="batch" ${job ? "" : "disabled"}>按批次勾选</button>
      <button type="button" data-entry-coverage="serial" ${job ? "" : "disabled"}>按制造番号逐台选择</button>
    </div>
    <p class="entry-help">批次和设备列表均严格限定为当前 JOB；逐台选择制造番号后会自动回写对应批次，覆盖台数自动计算。</p>
  </div>${!isInvoice && job ? `<div class="entry-section">
    <h4>应收逾期调整</h4>
    <fieldset id="entryOverdueAdjustment" class="entry-overdue-adjustment" disabled>
      <label>应收<select id="entryOverdueRow"><option value="">正在读取应收…</option></select></label>
      <label>调整理由<input id="entryOverdueReason" type="text" maxlength="120" placeholder="例如：手动调整误差" disabled></label>
      <button type="button" id="entryOverdueApply" disabled>标记为不逾期</button>
    </fieldset>
    <p class="entry-help">此操作保留应收余额，无需录入回款。调整后请到「设置 → 数据操作」保存数据库。</p>
  </div>` : ""}`;
}

function renderEntryBody() {
  const entry = state._entry;
  if (!entry) return;
  const job = s(entry.job);
  let html = "";
  if (entry.table === "合同订单") html = renderContractEntry();
  else if (entry.table === "付款条件") html = renderPaymentTermsEntry(job);
  else if (entry.table === "设备台账") html = renderDeviceEntry(job);
  else if (entry.table === "发货批次") html = renderShipmentEntry(job);
  else html = renderTransactionEntry(entry.table, job);
  $("entryBody").innerHTML = html;
  $("entryErrors").classList.add("hidden");
  $("entryErrors").innerHTML = "";
  if (entry.table === "付款条件" && job) updateEntryTermSummary();
  if (["开票记录", "回款记录"].includes(entry.table)) updateEntryCoveragePreview();
  if (entry.table === "回款记录") loadEntryReceivables(entry, job);
}

function openEntryModal(table, context = {}) {
  if (!ENTRY_TITLES[table] || !state.data) return;
  buildNocDatalists();
  const selectedIndexes = table === "设备台账" ? selectedRowIndexes(table) : [];
  const selectedDevice = selectedIndexes.length === 1
    ? state.data["设备台账"][selectedIndexes[0]] : null;
  const contextJob = s(context.job) || s(selectedDevice?.["JOB No"]) || currentContext().job;
  const contract = state.data["合同订单"].find((row) => s(row["JOB No"]) === contextJob);
  if ((table === "合同订单" || context.returnToOrder) && !contract) return;
  state._entry = {
    table,
    job: contract ? contextJob : "",
    recordId: s(contract?.["记录ID"]),
    returnToOrder: !!context.returnToOrder,
    deviceTargetId: s(selectedDevice?.["记录ID"]),
    draft: { "记录ID": newLocalId() },
  };
  $("entryTitle").textContent = ENTRY_TITLES[table];
  $("entryOk").textContent = table === "合同订单" ? "确认修改"
    : (table === "付款条件" ? "保存完整条款" : (table === "设备台账" ? "保存设备" : "确认录入"));
  $("entrySafety").textContent = table === "合同订单" ? "确认修改后请保存数据库；取消不会更改订单。"
    : ["开票记录", "回款记录"].includes(table)
    ? "JOB、客户、款类与覆盖范围会在提交时再次交叉校验。"
    : (table === "设备台账"
      ? "选择当前 JOB 的已有设备可修改型号和其他信息；也可新增设备。客户和验收状态自动生成。"
      : "客户及自动字段由关联数据生成；提交前会检查跨表引用。");
  renderEntryBody();
  $("entryModal").classList.remove("hidden");
}

function closeEntryModal() {
  closeDatePicker();
  $("entryModal").classList.add("hidden");
  state._entry = null;
}

function showEntryErrors(errors) {
  const box = $("entryErrors");
  box.innerHTML = `<b>请修正以下 ${errors.length} 处问题：</b><ul>${errors.map((error) => `<li>${esc(error)}</li>`).join("")}</ul>`;
  box.classList.remove("hidden");
  box.scrollIntoView({ block: "nearest" });
  toast(`请修正 ${errors.length} 处问题`, "error");
}

function updateEntryTermSummary() {
  const box = $("entryTermSummary");
  if (!box) return;
  const rows = [...document.querySelectorAll("#entryTermRows tr")];
  const meaningful = rows.filter((row) => row.querySelector(".et-kind").value);
  const total = meaningful.reduce((sum, row) => sum + (Number(row.querySelector(".et-ratio").value) || 0), 0);
  const ok = meaningful.length && Math.abs(total - 100) <= 0.01;
  box.textContent = meaningful.length ? `当前合计 ${total}% / ${meaningful.length} 条${ok ? "  ✓" : "  ⚠ 必须为 100%"}` : "尚未录入有效条款";
  box.style.color = ok ? "var(--ok)" : "var(--danger)";
}

function syncEntryTransactionDraft() {
  const entry = state._entry;
  if (!entry || !["开票记录", "回款记录"].includes(entry.table)) return;
  const draft = entry.draft;
  draft["JOB No"] = entry.job;
  draft["客户"] = customerForJob(entry.job);
  if ($("entryKind")) draft["款类"] = $("entryKind").value;
  if ($("entryTransactionDate")) draft[entry.table === "开票记录" ? "开票日" : "回款日"] = $("entryTransactionDate").value;
  if ($("entryAmount")) draft["含税金额"] = $("entryAmount").value === "" ? null : Number($("entryAmount").value);
  if (entry.table === "开票记录") {
    draft["状态"] = "已开";
    if ($("entryInvoiceDays")) draft["账期天数"] = $("entryInvoiceDays").value === "" ? null : Math.round(Number($("entryInvoiceDays").value));
  }
}

function updateEntryCoveragePreview() {
  const entry = state._entry, box = $("entryCoverageSummary");
  if (!entry || !box || !["开票记录", "回款记录"].includes(entry.table)) return;
  const draft = entry.draft;
  const batches = coverageValues(draft["覆盖批次"]);
  const serials = coverageValues(draft["覆盖製造番号"]);
  const devices = state.data["设备台账"].filter((row) => s(row["JOB No"]) === s(entry.job));
  const covered = devices.filter((device) => coverageMatches(draft, device));
  box.textContent = batches.length || serials.length
    ? `已选 ${batches.length} 个批次 · ${serials.length} 个制造番号 · 自动覆盖 ${covered.length} 台设备`
    : (devices.length ? `尚未选择 · 当前 JOB 共 ${devices.length} 台设备` : "该 JOB 暂无设备，可录入预付款/开票后稍后补覆盖范围");
}

function readEntryTerms() {
  return [...document.querySelectorAll("#entryTermRows tr")].map((row) => ({
    rid: row.dataset.rid || "",
    kind: row.querySelector(".et-kind").value,
    ratio: Number(row.querySelector(".et-ratio").value),
    days: Number(row.querySelector(".et-days").value),
    trigger: row.querySelector(".et-trigger").value,
    desc: row.querySelector(".et-desc").value.trim(),
  })).filter((row) => row.kind || row.ratio || row.days || row.trigger || row.desc);
}

function commitPaymentTermsEntry() {
  const job = s(state._entry.job), rows = readEntryTerms(), errors = [];
  const allowed = new Set(fieldsOf("付款条件").find((field) => field.name === "款类").options);
  if (!job || !customerForJob(job)) errors.push("请选择有效 JOB No");
  if (!rows.length) errors.push("至少录入一条付款条件");
  rows.forEach((row, index) => {
    if (!allowed.has(row.kind)) errors.push(`第 ${index + 1} 条款类无效`);
    if (!(row.ratio > 0 && row.ratio <= 100)) errors.push(`第 ${index + 1} 条比例必须大于 0 且不超过 100`);
    if (!Number.isInteger(row.days) || row.days < 0) errors.push(`第 ${index + 1} 条账期天数必须是非负整数`);
  });
  const total = rows.reduce((sum, row) => sum + (Number(row.ratio) || 0), 0);
  if (rows.length && Math.abs(total - 100) > 0.01) errors.push(`付款条件比例合计 ${total}% ≠ 100%`);

  const previous = state.data["付款条件"].filter((row) => s(row["JOB No"]) === job);
  const nextKinds = new Set(rows.map((row) => row.kind));
  const renames = new Map();
  for (const old of previous) {
    const oldKind = s(old["款类"]);
    if (!oldKind || nextKinds.has(oldKind)) continue;
    const replacement = rows.find((row) => row.rid && row.rid === s(old["记录ID"]) && row.kind !== oldKind);
    const referenced = ["开票记录", "回款记录"].some((table) => state.data[table].some((rec) =>
      s(rec["JOB No"]) === job && s(rec["款类"]) === oldKind));
    if (replacement) renames.set(oldKind, replacement.kind);
    else if (referenced) errors.push(`款类“${oldKind}”已被开票/回款引用，不能直接删除；请保留或改名`);
  }
  if (errors.length) return showEntryErrors(errors);

  const nextRows = rows.map((row) => ({
    "记录ID": row.rid || newLocalId(), "JOB No": job, "款类": row.kind,
    "比例%": row.ratio, "账期天数": row.days, "触发条件": row.trigger,
    "说明": row.desc,
  }));
  state.data["付款条件"] = state.data["付款条件"].filter((row) => s(row["JOB No"]) !== job).concat(nextRows);
  for (const [before, after] of renames) {
    for (const table of ["开票记录", "回款记录"]) {
      for (const rec of state.data[table]) {
        if (s(rec["JOB No"]) === job && s(rec["款类"]) === before) rec["款类"] = after;
      }
    }
  }
  finishEntryCommit("付款条件", job, nextRows.length, `已保存 ${job} 的 ${nextRows.length} 条付款条件`);
}

function commitDeviceEntry() {
  const job = s(state._entry.job), targetId = s(state._entry.deviceTargetId), errors = [];
  const batch = s($("entryBatch")?.value), model = s($("entryModel")?.value).trim();
  const serial = s($("entrySerial")?.value).trim(), machine = s($("entryMachine")?.value).trim();
  const priceRaw = $("entryPrice")?.value ?? "";
  const existingTarget = targetId ? state.data["设备台账"].find((row) =>
    s(row["JOB No"]) === job && s(row["记录ID"]) === targetId) : null;
  if (!job || !customerForJob(job)) errors.push("请选择有效 JOB No");
  if (targetId && !existingTarget) errors.push("所选设备已不存在，请重新选择");
  if (!model) errors.push("设备型号不能为空");
  if (!batch || !state.data["发货批次"].some((row) => s(row["JOB No"]) === job && s(row["发货批次"]) === batch)) {
    errors.push("必须选择当前 JOB 已存在的发货批次");
  }
  if (priceRaw !== "" && (!Number.isFinite(Number(priceRaw)) || Number(priceRaw) < 0)) errors.push("未税单价必须是非负数字");
  const start = s($("entryWarrantyStart")?.value), end = s($("entryWarrantyEnd")?.value);
  if (start && end && end < start) errors.push("质保结束日不能早于质保开始日");
  if (serial && state.data["设备台账"].some((row) => row !== existingTarget
      && s(row["JOB No"]) === job && s(row["製造番号"]) === serial && s(row["機番"]) === machine)) {
    errors.push(`设备业务键重复：${job} / ${serial} / ${machine || "空机番"}`);
  }
  if (errors.length) return showEntryErrors(errors);
  const record = {
    "JOB No": job, "PO No": s($("entryPo").value).trim(), "设备型号": model,
    "製造番号": serial, "機番": machine, "未税单价": priceRaw === "" ? null : Number(priceRaw),
    "是否无偿": $("entryFree").value || "否", "发货批次": batch,
    "送货单回收": $("entryReceipt").value, "质保开始日": start,
    "质保结束日": end, "质保期": s($("entryWarranty").value).trim(),
    "备注": s($("entryNote").value).trim(),
  };
  let target = existingTarget;
  if (target) Object.assign(target, record);
  else {
    target = { "记录ID": newLocalId(), ...record };
    state.data["设备台账"].push(target);
  }
  syncContractDeviceModels(job);
  finishEntryCommit("设备台账", job, 1, targetId ? `已修改设备 ${serial || model}` : `已新增设备 ${serial || model}`,
    state.data["设备台账"].indexOf(target));
}

function commitShipmentEntry() {
  const job = s(state._entry.job), batch = s($("entryShipmentName")?.value).trim(), errors = [];
  if (!job || !customerForJob(job)) errors.push("请选择有效 JOB No");
  if (!batch) errors.push("发货批次名不能为空");
  if (state.data["发货批次"].some((row) => s(row["JOB No"]) === job && s(row["发货批次"]) === batch)) errors.push(`该 JOB 已存在批次“${batch}”`);
  const selectedIds = new Set([...document.querySelectorAll(".entry-ship-device:checked")].map((box) => box.value));
  const selected = state.data["设备台账"].filter((row) => selectedIds.has(s(row["记录ID"])));
  if (selected.some((row) => s(row["JOB No"]) !== job)) errors.push("设备选择中出现了其他 JOB 的记录，请重新打开录入窗口");
  if (errors.length) return showEntryErrors(errors);
  const shipment = { "记录ID": newLocalId(), "JOB No": job, "发货批次": batch, "出荷日": s($("entryShipmentDate").value) };
  state.data["发货批次"].push(shipment);
  for (const device of selected) device["发货批次"] = batch;
  finishEntryCommit("发货批次", job, 1, `已新增批次 ${batch}${selected.length ? `，并移入 ${selected.length} 台设备` : ""}`,
    state.data["发货批次"].indexOf(shipment));
}

function isBlankTransaction(table, rec) {
  const dateField = table === "开票记录" ? "开票日" : "回款日";
  return !s(rec["款类"]) && !s(rec[dateField]) && !Number(rec["含税金额"])
    && !s(rec["覆盖批次"]) && !s(rec["覆盖製造番号"]);
}

function commitTransactionEntry() {
  syncEntryTransactionDraft();
  const entry = state._entry, table = entry.table, draft = entry.draft;
  const job = s(entry.job), errors = [], isInvoice = table === "开票记录";
  const dateField = isInvoice ? "开票日" : "回款日";
  const kinds = new Set(paymentKindsForJob(job));
  if (!job || !customerForJob(job)) errors.push("请选择有效 JOB No");
  if (!s(draft["款类"]) || !kinds.has(s(draft["款类"]))) errors.push("款类必须来自当前 JOB 已录入的付款条件");
  if (!s(draft[dateField])) errors.push(`${dateField}不能为空`);
  if (!(Number(draft["含税金额"]) > 0)) errors.push("含税金额必须大于 0");
  if (isInvoice && (!Number.isInteger(Number(draft["账期天数"])) || Number(draft["账期天数"]) < 0)) errors.push("账期天数必须是非负整数");
  const batches = coverageValues(draft["覆盖批次"]), serials = coverageValues(draft["覆盖製造番号"]);
  const jobDevices = state.data["设备台账"].filter((row) => s(row["JOB No"]) === job);
  const validBatches = new Set(state.data["发货批次"].filter((row) => s(row["JOB No"]) === job).map((row) => s(row["发货批次"])));
  const validSerials = new Set(jobDevices.map((row) => s(row["製造番号"])).filter(Boolean));
  const badBatch = batches.find((batch) => !validBatches.has(batch));
  const badSerial = serials.find((serial) => !validSerials.has(serial));
  if (badBatch) errors.push(`覆盖批次“${badBatch}”不属于当前 JOB`);
  if (badSerial) errors.push(`製造番号“${badSerial}”不属于当前 JOB`);
  if (jobDevices.length && !batches.length && !serials.length) errors.push("该 JOB 已有设备，必须按批次或制造番号选择覆盖范围");
  if (errors.length) return showEntryErrors(errors);

  const record = {
    "JOB No": job, "款类": s(draft["款类"]), [dateField]: s(draft[dateField]),
    "含税金额": Number(draft["含税金额"]), "覆盖批次": batches.join(";"),
    "覆盖製造番号": serials.join(";"),
  };
  if (isInvoice) {
    record["状态"] = "已开";
    record["账期天数"] = draft["账期天数"] == null || draft["账期天数"] === "" ? null : Number(draft["账期天数"]);
  }
  let target = state.data[table].find((row) => s(row["JOB No"]) === job && isBlankTransaction(table, row));
  if (target) Object.assign(target, record);
  else {
    target = { "记录ID": newLocalId(), ...record };
    state.data[table].push(target);
  }
  finishEntryCommit(table, job, 1, `已新增${isInvoice ? "开票" : "回款"}记录：${s(record["款类"])} / ${Number(record["含税金额"]).toLocaleString()}`,
    state.data[table].indexOf(target));
}

function finishEntryCommit(table, job, count, message, selectedIndex = null) {
  const returnToOrder = state._entry?.returnToOrder;
  state.dirty = true;
  const actions = {
    "合同订单": "edit_order",
    "付款条件": "edit_payment_terms",
    "设备台账": "add_device",
    "发货批次": "add_shipment_batch",
    "开票记录": "add_invoice",
    "回款记录": "add_payment",
  };
  markAuditAction(actions[table] || "entry_form");
  recomputeDerived();
  if (!returnToOrder) {
    state.jobFilter = new Set([job]);
    state.customerFilter = null;
    state.selection = selectedIndex === null ? new Set() : new Set([state.data[table][selectedIndex]["记录ID"]]);
  }
  closeEntryModal();
  if (returnToOrder) window.focusErpOrder(job, table === "付款条件" ? "付款条件" : "总览");
  else renderGrid();
  renderCounts();
  renderSummary();
  toast(message || `已录入 ${count} 条记录`, "ok");
}

function commitEntryModal() {
  if (!state._entry) return;
  if (state._entry.table === "合同订单") commitContractEntry();
  else if (state._entry.table === "付款条件") commitPaymentTermsEntry();
  else if (state._entry.table === "设备台账") commitDeviceEntry();
  else if (state._entry.table === "发货批次") commitShipmentEntry();
  else commitTransactionEntry();
}

$("entryBody").addEventListener("change", (event) => {
  const entry = state._entry;
  if (!entry) return;
  if (event.target.id === "entryOverdueRow") return selectEntryReceivable();
  if (event.target.id === "entryJob") {
    entry.job = event.target.value;
    entry.deviceTargetId = "";
    entry.draft = { "记录ID": newLocalId(), "JOB No": entry.job };
    renderEntryBody();
    return;
  }
  if (event.target.id === "entryDeviceTarget") {
    entry.deviceTargetId = event.target.value;
    renderEntryBody();
    return;
  }
  if (event.target.id === "entryKind" && entry.table === "开票记录") {
    const term = state.data["付款条件"].find((row) =>
      s(row["JOB No"]) === s(entry.job) && s(row["款类"]) === event.target.value);
    if ($("entryInvoiceDays")) $("entryInvoiceDays").value = term?.["账期天数"] ?? "";
  }
  syncEntryTransactionDraft();
});

$("entryBody").addEventListener("input", (event) => {
  if (event.target.closest("#entryTermRows")) updateEntryTermSummary();
  syncEntryTransactionDraft();
});

$("entryBody").addEventListener("click", (event) => {
  if (event.target.closest("#entryOverdueApply")) return applyEntryReceivableAdjustment();
  const action = event.target.closest("[data-entry-act]")?.dataset.entryAct;
  if (action === "add-term") {
    if (!$("entryTermRows")) return showEntryErrors(["请先选择 JOB No"]);
    $("entryTermRows").insertAdjacentHTML("beforeend", entryPaymentTermRow());
    updateEntryTermSummary();
    return;
  }
  if (action === "del-term") {
    event.target.closest("tr").remove();
    updateEntryTermSummary();
    return;
  }
  const templateKey = event.target.closest("[data-entry-template]")?.dataset.entryTemplate;
  if (templateKey) {
    if (!$("entryTermRows")) return showEntryErrors(["请先选择 JOB No"]);
    const terms = PAYMENT_TEMPLATES[templateKey] || [];
    $("entryTermRows").innerHTML = terms.map((term) => entryPaymentTermRow({
      "款类": term.kind, "比例%": term.ratio, "账期天数": term.days,
      "触发条件": term.trigger, "说明": term.desc,
    })).join("");
    updateEntryTermSummary();
    return;
  }
  const coverageMode = event.target.closest("[data-entry-coverage]")?.dataset.entryCoverage;
  if (coverageMode) {
    syncEntryTransactionDraft();
    if (!s(state._entry.job)) return showEntryErrors(["请先选择 JOB No"]);
    openCoverageModal(state._entry.table, -1, coverageMode === "batch" ? "覆盖批次" : "覆盖製造番号", state._entry.draft);
  }
});

$("entryClose").addEventListener("click", closeEntryModal);
$("entryCancel").addEventListener("click", closeEntryModal);
$("entryOk").addEventListener("click", commitEntryModal);
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && state._entry && !state._coverage) closeEntryModal();
});

// ========== 新建订单 modal ==========
const PAYMENT_TEMPLATES = {
  A: [
    { kind: "预付款", ratio: 30, days: 0, trigger: "合同生效后", desc: "合同生效后付 30% 预付款" },
    { kind: "发货款", ratio: 30, days: 30, trigger: "货到签收后", desc: "货到签收后 30 天付 30% 发货款" },
    { kind: "验收款", ratio: 30, days: 60, trigger: "验收合格后", desc: "验收合格后 60 天付 30% 验收款" },
    { kind: "质保款", ratio: 10, days: 30, trigger: "质保期满后", desc: "质保期满后 30 天付 10% 尾款" },
  ],
  B: [
    { kind: "预付款", ratio: 50, days: 0, trigger: "合同生效后", desc: "合同生效后付 50% 预付款" },
    { kind: "发货款", ratio: 50, days: 30, trigger: "货到签收后", desc: "货到签收后 30 天付 50% 发货款" },
  ],
  C: [
    { kind: "预付款", ratio: 30, days: 0, trigger: "合同生效后", desc: "合同生效后付 30% 预付款" },
    { kind: "到货款", ratio: 40, days: 30, trigger: "货到签收后", desc: "货到签收后 30 天付 40% 到货款" },
    { kind: "验收款", ratio: 20, days: 60, trigger: "验收合格后", desc: "验收合格后 60 天付 20% 验收款" },
    { kind: "质保款", ratio: 10, days: 30, trigger: "质保期满后", desc: "质保期满后 30 天付 10% 尾款" },
  ],
};

function suggestJobNo(kind) {
  const yy = String(new Date().getFullYear()).slice(-2);
  const re = new RegExp("^" + yy + "(BS|DS)(\\d{3})$");
  let max = 0;
  for (const c of state.data["合同订单"]) {
    const m = String(c["JOB No"] || "").match(re);
    if (m && m[1] === kind) max = Math.max(max, parseInt(m[2], 10));
  }
  const used = new Set(state.data["合同订单"].map(c => s(c["JOB No"])));
  let candidate;
  do { candidate = yy + kind + String(++max).padStart(3, "0"); } while (used.has(candidate));
  return candidate;
}

function buildNocDatalists() {
  const fill = (id, table, field) => {
    $(id).innerHTML = distinctValues(table, field).map((v) => `<option value="${esc(v)}">`).join("");
  };
  fill("dlCustomer", "合同订单", "客户");
  fill("dlAssist", "合同订单", "担当者");
  fill("dlModel", "设备台账", "设备型号");
  fill("dlShipMethod", "合同订单", "发货方式");
  fill("dlShipFrom", "合同订单", "发货地点");
  fill("dlShipTo", "合同订单", "送货地点");
  fill("dlPo", "设备台账", "PO No");
  fill("dlKind", "付款条件", "款类");
}

async function loadNocMasterData() {
  try {
    const master = await call("list_master_data");
    state._nocMasterData = master;
    const appendUnique = (id, values) => {
      const list = $(id);
      const existing = new Set([...list.querySelectorAll("option")].map((o) => o.value));
      for (const value of values.filter(Boolean)) {
        if (existing.has(value)) continue;
        list.insertAdjacentHTML("beforeend", `<option value="${esc(value)}">`);
        existing.add(value);
      }
    };
    appendUnique("dlCustomer", (master.customers || []).map((x) => x.name));
    appendUnique("dlModel", (master.models || []).map((x) => x.model));
    appendUnique("dlAssist", (master.customers || []).map((x) => x.salesperson));
    appendUnique("dlShipTo", (master.customers || []).map((x) => x.ship_to));
    const select = $("nocMasterTermTemplate");
    select.innerHTML = '<option value="">主数据模板</option>' +
      (master.payment_templates || []).filter((x) => x.active !== 0).map((x) =>
        `<option value="${esc(x.template_id)}">${esc(x.name)}${x.currency ? " · " + esc(x.currency) : ""}</option>`
      ).join("");
  } catch (error) {
    console.warn("master data unavailable", error);
  }
}

function fillNocMasterTemplate(templateId) {
  if (!templateId || !state._nocMasterData) return;
  const template = (state._nocMasterData.payment_templates || []).find((x) => x.template_id === templateId);
  if (!template) return;
  $("nocPaymentPreset").value = "";
  $("nocTermRows").innerHTML = "";
  for (const item of (template.items || [])) {
    addNocTermRow(item.kind, item.ratio, item.days, item.trigger, item.description_zh || item.description || "");
  }
  if (!(template.items || []).length) addNocTermRow();
  nocTermSummary();
}

async function loadNocPaymentPresets(customer = $("nocCustomer")?.value || "") {
  const select = $("nocPaymentPreset");
  const request = (state._nocPaymentPresetRequest || 0) + 1;
  state._nocPaymentPresetRequest = request;
  try {
    const options = (await call("quotation_options", customer, "zh")).payment_options || [];
    if (request !== state._nocPaymentPresetRequest) return;
    state._nocPaymentOptions = options;
    select.value = "";
    select.innerHTML = '<option value="">手动输入 / 选择历史条款</option>' + options.map((item, index) => {
      const customer = item.customer ? ` · ${item.customer}` : "";
      return `<option value="${index}">${esc(item.description_zh || `${item.ratio}% ${item.kind}`)}${esc(customer)}</option>`;
    }).join("");
  } catch (error) {
    if (request !== state._nocPaymentPresetRequest) return;
    select.innerHTML = '<option value="">付款条件读取失败</option>';
    console.warn("payment presets unavailable", error);
  }
}

function applyNocPaymentPreset(index) {
  if (index === "") return;
  const option = state._nocPaymentOptions?.[Number(index)];
  if (!option) return;
  const items = option.items?.length ? option.items : [option];
  $("nocMasterTermTemplate").value = "";
  $("nocTermRows").innerHTML = "";
  for (const item of items) {
    addNocTermRow(item.kind, item.ratio, item.days, item.trigger,
      item.description_zh || item.description || item.description_en || "");
  }
  if (!items.length) addNocTermRow();
  nocTermSummary();
}

function applyNocCustomerMasterDefaults() {
  const name = $("nocCustomer").value.trim();
  const customer = (state._nocMasterData?.customers || []).find((x) => x.name === name && !x.inferred);
  if (!customer) return;
  if (customer.currency) $("nocCurrency").value = customer.currency;
  if (customer.salesperson && !$("nocAssist").value.trim()) $("nocAssist").value = customer.salesperson;
  if (customer.ship_to && !$("nocShipTo").value.trim()) $("nocShipTo").value = customer.ship_to;
}

function nocDevRowHtml() {
  return `<tr>
    <td><input class="nd-model" list="dlModel" autocomplete="off" placeholder="型号"></td>
    <td><input class="nd-qty" type="number" min="1" step="1" value="1"></td>
    <td><select class="nd-batch" aria-label="发货批次"></select></td>
    <td><input class="nd-price" type="number" step="any" placeholder="0"></td>
    <td><input class="nd-po" list="dlPo" autocomplete="off"></td>
    <td><select class="nd-free"><option>否</option><option>是</option></select></td>
    <td class="noc-del"><button type="button" class="nd-del">✕</button></td>
  </tr>`;
}

function nocBatchEntries() {
  return [...document.querySelectorAll("#nocBatchRows tr")].map((tr) => ({
    id: tr.dataset.batchId,
    name: tr.querySelector(".nb-name").value.trim(),
    shipDate: tr.querySelector(".nb-date").value,
  }));
}

function syncNocBatchSelectors() {
  const batches = nocBatchEntries();
  const options = batches.map((batch) =>
    `<option value="${esc(batch.id)}">${esc(batch.name || "（未填写）")}</option>`
  ).join("");
  document.querySelectorAll("#nocDevRows .nd-batch").forEach((select) => {
    const selected = select.value;
    select.innerHTML = options || '<option value="">请先添加发货批次</option>';
    select.disabled = !batches.length;
    select.value = batches.some((batch) => batch.id === selected)
      ? selected : (batches[0]?.id || "");
  });
}

function addNocBatchRow(name, shipDate = "") {
  const tr = document.createElement("tr");
  tr.dataset.batchId = newLocalId();
  tr.innerHTML = `<td><input class="nb-name" autocomplete="off" placeholder="发货批次名" value="${esc(name || "")}"></td>
    <td><input class="nb-date" type="date" aria-label="出荷日（可选）" value="${esc(shipDate || "")}"></td>
    <td class="noc-del"><button type="button" class="nb-del" title="删除批次">✕</button></td>`;
  $("nocBatchRows").appendChild(tr);
  syncNocBatchSelectors();
  nocUpdateSummary();
  return tr.dataset.batchId;
}

function nextNocBatchName() {
  const existing = new Set(nocBatchEntries().map((batch) => batch.name));
  let number = 1;
  while (existing.has(String(number))) number += 1;
  return String(number);
}

function nocUpdateSummary() {
  let qty = 0;
  const models = new Set();
  const batchCounts = new Map(nocBatchEntries().map((batch) => [batch.id, 0]));
  document.querySelectorAll("#nocDevRows tr").forEach((tr) => {
    const q = parseInt(tr.querySelector(".nd-qty").value, 10);
    const m = tr.querySelector(".nd-model").value.trim();
    if (m && q > 0) {
      qty += q;
      models.add(m);
      const batchId = tr.querySelector(".nd-batch").value;
      if (batchCounts.has(batchId)) batchCounts.set(batchId, batchCounts.get(batchId) + q);
    }
  });
  $("nocDevSummary").textContent = "合计 " + qty + " 台 / " + models.size + " 个型号";
  $("nocBatchSummary").textContent = nocBatchEntries().map((batch) =>
    `${batch.name || "（未填写）"}：${batchCounts.get(batch.id) || 0} 台`
  ).join(" · ");
}

function addNocDeviceRow() {
  const tr = document.createElement("tr");
  tr.innerHTML = nocDevRowHtml();
  $("nocDevRows").appendChild(tr);
  syncNocBatchSelectors();
}

function nocTermRowHtml() {
  return `<tr>
    <td><select class="nt-kind">${entrySchemaOptions("付款条件", "款类", "", "选择款类")}</select></td>
    <td><input class="nt-ratio" type="number" min="0" max="100" step="any" placeholder="0"></td>
    <td><input class="nt-days" type="number" min="0" step="1" placeholder="0"></td>
    <td><select class="nt-trigger">${entrySchemaOptions("付款条件", "触发条件", "", "选择触发条件")}</select></td>
    <td><input class="nt-desc" autocomplete="off" placeholder="条款说明"></td>
    <td class="noc-del"><button type="button" class="nt-del">✕</button></td>
  </tr>`;
}
function addNocTermRow(kind, ratio, days, trigger, desc) {
  const tr = document.createElement("tr");
  tr.innerHTML = nocTermRowHtml();
  $("nocTermRows").appendChild(tr);
  if (kind !== undefined && kind !== "") {
    tr.querySelector(".nt-kind").value = kind;
    tr.querySelector(".nt-ratio").value = ratio;
    tr.querySelector(".nt-days").value = days;
    tr.querySelector(".nt-trigger").value = trigger || "";
    tr.querySelector(".nt-desc").value = desc || "";
  }
}
function nocTermSummary() {
  let total = 0, n = 0;
  document.querySelectorAll("#nocTermRows tr").forEach((tr) => {
    const k = tr.querySelector(".nt-kind").value.trim();
    const r = Number(tr.querySelector(".nt-ratio").value) || 0;
    if (k) { total += r; n++; }
  });
  const sum = $("nocTermSummary");
  if (!n) { sum.textContent = ""; sum.style.color = ""; return; }
  const ok = Math.abs(total - 100) <= 0.01;
  sum.textContent = "合计 " + total + "% / " + n + " 条" + (ok ? "  ✓" : "  ⚠ 应为 100%");
  sum.style.color = ok ? "var(--ok)" : "var(--danger)";
}

async function loadNocQuoteTemplates(selected = "") {
  const select = $("nocQuoteTemplate");
  if (!select) return;
  try {
    const quotes = await call("list_quotations", "");
    select.innerHTML = '<option value="">不从报价导入</option>' + quotes.map((quote) =>
      `<option value="${esc(quote.quote_id)}">${esc(quote.quote_no)} · ${esc(quote.customer)} · ${esc(quote.models || quote.subject || "无型号")}</option>`
    ).join("");
    select.value = selected;
  } catch (error) {
    select.innerHTML = '<option value="">报价读取失败</option>';
    toast(String(error), "error");
  }
}

async function applyQuoteToNocForm(quoteId) {
  if (!quoteId) { state._nocQuote = null; return; }
  try {
    const quote = await call("get_quotation", quoteId);
    state._nocQuote = quote;
    $("nocCustomer").value = s(quote.customer);
    $("nocAssist").value = s(quote.salesperson);
    $("nocContent").value = s(quote.description || quote.subject);
    $("nocCurrency").value = s(quote.currency) || "RMB";
    $("nocShipTo").value = s(quote.ship_to);
    $("nocNote").value = [
      s(quote.notes), quote.warranty ? `质保：${quote.warranty}` : "",
      quote.incoterm ? `贸易条款：${quote.incoterm}` : "", quote.quote_no ? `报价单：${quote.quote_no}` : "",
      quote.payment_terms ? `付款条件：${quote.payment_terms}` : "",
    ].filter(Boolean).join("；");
    $("nocDevRows").innerHTML = "";
    for (const item of (quote.items || [])) {
      addNocDeviceRow();
      const row = $("nocDevRows").lastElementChild;
      row.querySelector(".nd-model").value = s(item.model);
      row.querySelector(".nd-qty").value = Number(item.quantity) || 1;
      const quotedPrice = Number(item.unit_price) || 0;
      const taxRate = Number(quote.tax_rate) || 0;
      const untaxedPrice = quote.price_basis === "tax_inclusive" && taxRate
        ? Math.round((quotedPrice / (1 + taxRate / 100) + Number.EPSILON) * 100) / 100
        : quotedPrice;
      row.querySelector(".nd-price").value = untaxedPrice;
    }
    if (!quote.items?.length) addNocDeviceRow();
    $("nocMasterTermTemplate").value = "";
    $("nocPaymentPreset").value = "";
    $("nocTermRows").innerHTML = "";
    const terms = quote.payment_items || [];
    if (terms.length) {
      for (const term of terms) addNocTermRow(term.kind, term.ratio, term.days, term.trigger, term.description_zh || term.description_en);
    } else {
      addNocTermRow();
    }
    await loadNocPaymentPresets(s(quote.customer));
    nocUpdateSummary();
    nocTermSummary();
    toast(`已从 ${quote.quote_no} 带入订单头、${quote.items?.length || 0} 个型号和付款条件`, "ok");
  } catch (error) { toast(String(error), "error"); }
}

async function openNewOrder() {
  if (!state.data) return;
  buildNocDatalists();
  $("nocJobKind").value = $("nocJob").value = "";
  $("nocCustomer").value = "";
  $("nocAssist").value = "朱方周";
  $("nocContent").value = "";
  $("nocCurrency").value = "RMB";
  $("nocShipMethod").value = "";
  $("nocShipFrom").value = "";
  $("nocShipTo").value = "";
  $("nocNote").value = "";
  $("nocBatchRows").innerHTML = "";
  $("nocDevRows").innerHTML = "";
  addNocBatchRow("1");
  $("nocTermRows").innerHTML = "";
  $("nocMasterTermTemplate").value = "";
  $("nocPaymentPreset").value = "";
  addNocTermRow();
  nocTermSummary();
  addNocDeviceRow();
  nocUpdateSummary();
  $("nocErrors").classList.add("hidden");
  $("nocErrors").innerHTML = "";
  state._nocSubmitting = false;
  state._nocQuote = null;
  $("newOrderModal").classList.remove("hidden");
  await Promise.all([loadNocQuoteTemplates(), loadNocMasterData(), loadNocPaymentPresets()]);
}

function closeNewOrder() { $("newOrderModal").classList.add("hidden"); }

function readNocForm() {
  const devices = [];
  document.querySelectorAll("#nocDevRows tr").forEach((tr) => {
    devices.push({
      model: tr.querySelector(".nd-model").value.trim(),
      qty: parseInt(tr.querySelector(".nd-qty").value, 10),
      batchId: tr.querySelector(".nd-batch").value,
      price: tr.querySelector(".nd-price").value,
      po: tr.querySelector(".nd-po").value.trim(),
      free: tr.querySelector(".nd-free").value,
    });
  });
  return {
    job: $("nocJob").value.trim(),
    customer: $("nocCustomer").value.trim(),
    assist: $("nocAssist").value.trim(),
    content: $("nocContent").value.trim(),
    currency: $("nocCurrency").value,
    shipMethod: $("nocShipMethod").value.trim(),
    shipFrom: $("nocShipFrom").value.trim(),
    shipTo: $("nocShipTo").value.trim(),
    note: $("nocNote").value.trim(),
    batches: nocBatchEntries(),
    sourceQuoteId: $("nocQuoteTemplate").value || "",
    sourceQuoteNo: state._nocQuote && state._nocQuote.quote_id === $("nocQuoteTemplate").value
      ? s(state._nocQuote.quote_no) : "",
    devices,
    terms: [...document.querySelectorAll("#nocTermRows tr")].map((tr) => ({
      kind: tr.querySelector(".nt-kind").value.trim(),
      ratio: Number(tr.querySelector(".nt-ratio").value) || 0,
      days: Number(tr.querySelector(".nt-days").value) || 0,
      trigger: tr.querySelector(".nt-trigger").value,
      desc: tr.querySelector(".nt-desc").value.trim(),
    })).filter((t) => t.kind),
  };
}

function validateNoc(f) {
  const errs = [];
  const error = jobNoError(f.job);
  if (error) errs.push(error);
  else if (state.data["合同订单"].some((c) => String(c["JOB No"]) === f.job)) errs.push("JOB No 已存在：" + f.job);
  if (!f.customer) errs.push("客户不能为空");
  const batches = Array.isArray(f.batches) ? f.batches : [];
  if (!batches.length) errs.push("至少添加 1 条发货批次");
  const batchNames = new Set();
  const i18n = (value) => window.I18N?.t(value) || value;
  batches.forEach((batch, index) => {
    const name = s(batch.name);
    if (!name) errs.push(`第 ${index + 1} 条：${i18n("发货批次名称不能为空")}`);
    else if (batchNames.has(name)) errs.push(`${i18n("发货批次名称重复")}：${name}`);
    batchNames.add(name);
  });
  const batchIds = new Set(batches.map((batch) => batch.id));
  const devs = f.devices.filter((d) => d.model && d.qty > 0);
  if (!devs.length) errs.push("至少添加 1 行设备（型号非空、台数>0）");
  f.devices.forEach((d, i) => {
    if (d.qty > 0 && !d.model) errs.push("第 " + (i + 1) + " 行设备缺少型号");
    if (d.model && d.qty > 0 && !batchIds.has(d.batchId)) {
      errs.push(`第 ${i + 1} 行：${i18n("设备行必须选择有效的发货批次")}`);
    }
  });
  if (f.terms.length) {
    const allowedKinds = new Set(fieldsOf("付款条件").find((field) => field.name === "款类").options);
    f.terms.forEach((term, index) => {
      if (!allowedKinds.has(term.kind)) errs.push("第 " + (index + 1) + " 条付款款类无效");
      if (!(term.ratio > 0 && term.ratio <= 100)) errs.push("第 " + (index + 1) + " 条付款比例必须大于 0 且不超过 100");
      if (!Number.isInteger(term.days) || term.days < 0) errs.push("第 " + (index + 1) + " 条账期天数必须是非负整数");
    });
    const sum = f.terms.reduce((a, t) => a + Number(t.ratio), 0);
    if (Math.abs(sum - 100) > 0.01) errs.push("付款条件比例合计 " + sum + "% ≠ 100%（或全部留空建空占位）");
  }
  return { ok: !errs.length, errors: errs };
}

function showNocErrors(errors) {
  const box = $("nocErrors");
  box.innerHTML = "<b>请修正以下 " + errors.length + " 处问题：</b><ul>" +
    errors.map((e) => "<li>" + esc(e) + "</li>").join("") + "</ul>";
  box.classList.remove("hidden");
}

function commitNewOrder(f) {
  const ts = Date.now();
  let rid = 0;
  const newId = () => "local-" + ts + "-" + (++rid);
  const job = f.job;
  const batchNames = new Map(f.batches.map((batch) => [batch.id, batch.name]));

  state.data["合同订单"].push({
    "记录ID": newId(), "JOB No": job, "客户": f.customer, "担当者": f.assist,
    "订单内容": f.content, "发货方式": f.shipMethod, "发货地点": f.shipFrom,
    "送货地点": f.shipTo, "币种": f.currency || "RMB",
    "来源报价ID": f.sourceQuoteId || "", "来源报价单号": f.sourceQuoteNo || "", "备注": f.note,
  });
  for (const d of f.devices) {
    if (!d.model || !(d.qty > 0)) continue;
    for (let i = 0; i < d.qty; i++) {
      state.data["设备台账"].push({
        "记录ID": newId(), "JOB No": job, "PO No": d.po, "设备型号": d.model,
        "未税单价": Number(d.price) || 0, "是否无偿": d.free,
        "发货批次": batchNames.get(d.batchId) || "",
      });
    }
  }
  for (const batch of f.batches) {
    state.data["发货批次"].push({
      "记录ID": newId(), "JOB No": job, "发货批次": batch.name, "出荷日": batch.shipDate,
    });
  }
  if (f.terms.length) {
    for (const t of f.terms) {
      state.data["付款条件"].push({
        "记录ID": newId(), "JOB No": job, "款类": t.kind, "比例%": Number(t.ratio),
        "账期天数": Number(t.days), "触发条件": t.trigger, "说明": t.desc,
      });
    }
  } else {
    state.data["付款条件"].push({ "记录ID": newId(), "JOB No": job }); // 空占位
  }
  // 开票/回款各建一条空占位：保证六表都有该 JOB 的记录（以 JOB No 索引），切表不空
  state.data["开票记录"].push({ "记录ID": newId(), "JOB No": job });
  state.data["回款记录"].push({ "记录ID": newId(), "JOB No": job });

  state.dirty = true;
  markAuditAction("new_order");
  recomputeDerived();
  window.focusErpOrder(job);
  renderCounts();
  closeNewOrder();
  const total = f.devices.reduce((a, d) => a + (d.qty > 0 ? d.qty : 0), 0);
  toast("已创建订单 " + job + "（" + total + " 台）；请保存数据库", "ok");
}

$("nocClose").addEventListener("click", closeNewOrder);
$("nocCancel").addEventListener("click", closeNewOrder);
$("nocAddBatch").addEventListener("click", () => addNocBatchRow(nextNocBatchName()));
$("nocBatchRows").addEventListener("input", () => {
  syncNocBatchSelectors();
  nocUpdateSummary();
});
$("nocBatchRows").addEventListener("click", (e) => {
  const del = e.target.closest(".nb-del");
  if (!del) return;
  const row = del.closest("tr");
  if (document.querySelectorAll("#nocBatchRows tr").length <= 1) {
    toast("至少保留 1 条发货批次", "error");
    return;
  }
  const batchId = row.dataset.batchId;
  const inUse = [...document.querySelectorAll("#nocDevRows tr")].some((device) =>
    device.querySelector(".nd-model").value.trim()
      && parseInt(device.querySelector(".nd-qty").value, 10) > 0
      && device.querySelector(".nd-batch").value === batchId
  );
  if (inUse) {
    toast(window.I18N?.t("该批次已有设备使用，请先调整设备行的批次再删除")
      || "该批次已有设备使用，请先调整设备行的批次再删除", "error");
    return;
  }
  row.remove();
  syncNocBatchSelectors();
  nocUpdateSummary();
});
$("nocAddDev").addEventListener("click", () => { addNocDeviceRow(); nocUpdateSummary(); });
$("nocDevRows").addEventListener("input", nocUpdateSummary);
$("nocDevRows").addEventListener("change", nocUpdateSummary);
$("nocDevRows").addEventListener("click", (e) => {
  const del = e.target.closest(".nd-del");
  if (!del) return;
  if (document.querySelectorAll("#nocDevRows tr").length > 1) {
    del.closest("tr").remove();
    nocUpdateSummary();
  }
});
$("nocJob").addEventListener("input", () => { $("nocJobKind").value = ""; });
$("nocJobKind").addEventListener("change", e => {
  if (e.target.value) $("nocJob").value = suggestJobNo(e.target.value);
  $("nocJob").select();
});
$("nocQuoteTemplate").addEventListener("change", (e) => applyQuoteToNocForm(e.target.value));
$("nocMasterTermTemplate").addEventListener("change", (e) => fillNocMasterTemplate(e.target.value));
$("nocPaymentPreset").addEventListener("change", (e) => applyNocPaymentPreset(e.target.value));
$("nocCustomer").addEventListener("change", () => {
  applyNocCustomerMasterDefaults();
  loadNocPaymentPresets();
});
$("nocAddTerm").addEventListener("click", () => { addNocTermRow(); nocTermSummary(); });
$("nocTermRows").addEventListener("input", nocTermSummary);
$("nocTermRows").addEventListener("click", (e) => {
  const del = e.target.closest(".nt-del");
  if (!del) return;
  del.closest("tr").remove();
  nocTermSummary();
});
$("nocOk").addEventListener("click", () => {
  if (state._nocSubmitting) return;
  const f = readNocForm();
  const v = validateNoc(f);
  if (!v.ok) { showNocErrors(v.errors); toast("请修正 " + v.errors.length + " 处问题", "error"); return; }
  state._nocSubmitting = true;
  commitNewOrder(f);
});
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && !$("newOrderModal").classList.contains("hidden")) closeNewOrder();
});
