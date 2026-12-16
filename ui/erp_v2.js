"use strict";

(function () {
  const oldSwitchTab = window.switchTab;
  const oldRenderAll = window.renderAll;
  let selectedJob = "";
  let acceptanceFilter = "pending";
  let orderOrigin = null;
  let relatedView = null;
  let orderStage = "";
  let orderScope = "";
  let orderSort = { key: "job", direction: -1 };
  let workLane = "";
  let visibleOrders = [];
  let searchRecords = [];
  let orderEvents = new Map();
  let nextActions = new Map();
  let searchSelection = -1;
  let currentView = "工作台";
  let workspaceStore = "";
  const main = document.querySelector("main");
  const orderScopes = {
    ship: ["待发货", (x) => x.device_count > 0 && x.ship_pct < 100],
    accept: ["待验收", (x) => x.pending_accept > 0]
  };
  const actionLanes = {
    shipment_due: ["发货", "发货"], acceptance_wait: ["验收", "验收"],
    missing_serial: ["设备", "设备"], ar_confirm: ["财务", "应收"],
    ar_due: ["财务", "应收"], ar_overdue: ["财务", "应收"]
  };
  const flowTabs = { order: "总览", shipment: "发货", invoice: "开票", payment: "回款" };
  const flowLabels = { order: "合同生效", shipment: "批次出货", invoice: "开票", payment: "回款" };
  let erpWorkspace = null;
  let erpMasterData = null;
  let selectedDetailTab = "总览";
  let selectedFinanceBucket = "";
  let workspaceRequest = 0;
  let pendingWorkspace = null;
  let workspaceDirty = true;
  let workspaceTimer = null;

  function money(value, currency) {
    if (value === null || value === undefined) return "未确定";
    const n = Number(value) || 0;
    const code = currency === "RMB" ? "CNY" : currency;
    if (/^[A-Z]{3}$/.test(code || "")) {
      return n.toLocaleString(window.I18N?.locale?.(), { style: "currency", currency: code, currencyDisplay: "code", minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    return [currency, n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })].filter(Boolean).join(" ");
  }

  function tr(value) {
    return window.I18N?.t?.(value) || value;
  }

  function snapshots() {
    return erpWorkspace?.orders || [];
  }

  function recordsFor(table, job) {
    const rows = (state.data?.[table] || []).filter(function (row) {
      return s(row["JOB No"]) === job;
    });
    return window.sortTableRows ? window.sortTableRows(table, rows) : rows;
  }

  function formatAmounts(amounts) {
    const entries = Object.entries(amounts || {});
    return entries.length
      ? entries.map(function (entry) { return money(entry[1], entry[0]); }).join(" / ")
      : money(0, "RMB");
  }

  async function refreshErpWorkspace() {
    if (!state.data) return;
    clearTimeout(workspaceTimer);
    if (workspaceStore !== state.storePath) {
      workspaceStore = state.storePath;
      erpWorkspace = null;
      erpMasterData = null;
      searchRecords = [];
      selectedFinanceBucket = "";
      $("erpFinanceFilter").value = "";
      $("erpGlobalSearch").value = "";
      closeSearch();
      orderScope = orderStage = workLane = "";
      $("erpOrderSearch").value = "";
      selectedJob = "";
      orderOrigin = null;
      clearRelatedView();
    }
    const request = ++workspaceRequest;
    pendingWorkspace = request;
    const started = performance.now();
    const status = $("erpRefreshStatus");
    if (status) { status.classList.remove("hidden"); status.textContent = "正在重新计算订单、财务和待办…"; }
    const snapshot = JSON.parse(JSON.stringify({ data: state.data, rules: state.rules }));
    try {
      const result = await call("get_erp_workspace", snapshot.data, snapshot.rules);
      if (request !== workspaceRequest) return;
      const received = performance.now();
      erpWorkspace = result;
      workspaceDirty = false;
      searchRecords = buildSearchRecords();
      nextActions = new Map();
      for (const action of result.actions || []) {
        if (action.job && !nextActions.has(action.job)) nextActions.set(action.job, action);
      }
      orderEvents = buildOrderEvents();
      if (status) status.classList.add("hidden");
      if (currentView === "工作台") renderDashboard();
      if (currentView === "订单中心") renderOrderCenter();
      if (currentView === "财务驾驶舱") renderFinance();
      renderLocation();
      if (document.activeElement === $("erpGlobalSearch")) paintSearch();
      if (window.I18N?.apply) window.I18N.apply(document.body);
      const timing = window.ledgerStartup;
      if (timing?.loaded && !timing.done) {
        timing.done = true;
        requestAnimationFrame(() => requestAnimationFrame(() => {
          const end = performance.now();
          const ms = n => Math.round(n) + " ms";
          $("startupTiming").textContent = [
            "首屏 " + ms(end), "页面及连接 " + ms(timing.connected),
            "读取 " + ms(timing.loaded - timing.connected), "初始化 " + ms(started - timing.loaded),
            "汇总请求 " + ms(received - started), "显示 " + ms(end - received)
          ].join(" · ");
        }));
      }
    } catch (error) {
      if (request !== workspaceRequest) return;
      workspaceDirty = true;
      if (status) status.textContent = "汇总刷新失败，当前显示的结果可能不是最新数据；切换回工作台可重试。";
      console.error("ERP workspace:", error);
      if (state.tab === "工作台" || state.tab === "订单中心" || state.tab === "财务驾驶舱") {
        toast(String(error), "error");
      }
    } finally {
      if (pendingWorkspace === request) pendingWorkspace = null;
    }
  }

  window.invalidateErpWorkspace = function () {
    workspaceDirty = true;
    ++workspaceRequest;
    clearTimeout(workspaceTimer);
    const status = $("erpRefreshStatus");
    if (status) { status.classList.remove("hidden"); status.textContent = "数据已修改，汇总正在刷新…"; }
    workspaceTimer = setTimeout(refreshErpWorkspace, 250);
  };

  function progress(value) {
    return '<span class="erp-progress"><i><b style="width:' + value + '%"></b></i><span>' + value + '%</span></span>';
  }

  function orderContentLines(value) {
    return s(value).split(/[;；,，、\r\n]+/).map(function (part) {
      return part.trim();
    }).filter(Boolean).join("\n");
  }

  function filterTab(attr, value, label, count, active) {
    return '<button type="button" ' + attr + '="' + esc(value) + '" aria-pressed="' + active + '">' +
      '<span>' + esc(label) + '</span><small>' + count + '</small></button>';
  }

  function orderSearchText(x) {
    return [x.job, x.customer, x.content, x.source_quote_no].join(" ").toLowerCase();
  }

  function renderOrderList() {
    const query = $("erpOrderSearch").value.trim().toLowerCase();
    const poJobs = new Set(query ? searchRecords.filter((record) => record.po.includes(query)).map((record) => record.job) : []);
    const scope = orderScopes[orderScope];
    const eligible = snapshots().filter((x) => (!scope || scope[1](x)) &&
      (!query || orderSearchText(x).includes(query) || poJobs.has(x.job)));
    const stages = (erpWorkspace.stage_counts || []).filter((item) => item.count > 0);
    const stageCounts = new Map();
    for (const order of eligible) stageCounts.set(order.stage, (stageCounts.get(order.stage) || 0) + 1);
    if (orderStage && !stages.some((item) => item.stage === orderStage)) orderStage = "";
    $("erpOrderStages").innerHTML = filterTab("data-order-stage", "", "全部订单", eligible.length, !orderStage) +
      stages.map(({ stage }) => filterTab("data-order-stage", stage, stage, stageCounts.get(stage) || 0, stage === orderStage)).join("");
    const rows = eligible.filter((x) => !orderStage || orderStage === x.stage);
    const { key, direction } = orderSort;
    rows.sort((a, b) => {
      if (key === "total_untaxed") {
        const currencyOrder = a.currency.localeCompare(b.currency);
        if (currencyOrder) return currencyOrder;
      }
      return direction * (key === "total_untaxed" ? a.expected_gross - b.expected_gross : a[key].localeCompare(b[key], undefined, { numeric: true })) ||
        b.job.localeCompare(a.job);
    });
    visibleOrders = rows;
    document.querySelectorAll("[data-order-sort]").forEach((button) => {
      button.parentElement.setAttribute("aria-sort", button.dataset.orderSort === key ? (direction === 1 ? "ascending" : "descending") : "none");
    });
    const scopeButton = $("erpClearOrderScope");
    scopeButton.classList.toggle("hidden", !scope);
    scopeButton.innerHTML = scope ? '<span>' + esc(scope[0]) + '</span> ×' : "";
    scopeButton.setAttribute("aria-label", "清除指标筛选");
    $("erpOrderCount").textContent = rows.length + " / " + snapshots().length + " 个订单";
    $("erpOrderCsv").disabled = !rows.length;
    const totals = Object.create(null);
    const contracts = new Map((state.data["合同订单"] || []).map((row) => [s(row["JOB No"]), row]));
    const deviceRows = state.data["设备台账"] || [];
    $("erpOrderRows").innerHTML = rows.map(function (x) {
      totals[x.currency] = (totals[x.currency] || 0) + Math.round(x.expected_gross * 100);
      const next = nextActions.get(x.job);
      const contract = contracts.get(x.job) || {};
      const po = deviceRows.find((row) => s(row["JOB No"]) === x.job && s(row["PO No"]))?.["PO No"] || "—";
      const recent = orderEvents.get(x.job)?.[0];
      const updated = recent?.date || parseDateInput(contract["合同生效日"]).value || "";
      const rail = Array.from({ length: 6 }, (_, i) => '<i class="' +
        (i < x.stage_index ? "done" : i === x.stage_index ? "current" : "") + '"></i>').join("");
      return '<tr data-job="' + esc(x.job) + '"><td class="erp-order-number"><button class="erp-text-button erp-job" data-job="' + esc(x.job) + '">' + esc(x.job) +
        '</button><small>' + esc(po) + '</small></td><td class="erp-order-content" title="' + esc(x.customer + " · " + x.content) + '"><strong>' + esc(x.customer) + '</strong><small>' + esc(orderContentLines(x.content)) +
        '</small></td><td class="erp-contract-value">' + esc(money(x.expected_gross, x.currency)) + '<small>待收 ' +
        esc(money(x.outstanding, x.currency)) + '</small></td><td><span class="erp-link-rail" aria-label="业务进度">' + rail +
        '</span></td><td class="erp-stage-cell"><span class="erp-stage-pill ' + esc(x.risk_level) + '">' + esc(x.stage) + '</span><small>' + esc(x.risk_label) +
        '</small></td><td class="erp-table-action">' +
        (next ? '<button class="erp-text-button" data-job="' + esc(x.job) + '" data-archive-tab="' + actionTab(next) +
          '">' + esc(next.title) + '</button>' : "—") + '</td><td class="erp-update-date">' + esc(updated || "—") +
        (recent ? '<small>' + esc(flowLabels[recent.node.type] || "更新") + '</small>' : "") + '</td></tr>';
    }).join("") || '<tr><td colspan="7" class="erp-table-empty">没有匹配订单</td></tr>';
    $("erpOrderTotals").innerHTML = rows.length ? '<tr><th scope="row" colspan="2">筛选结果合计</th><td class="numeric">' +
      Object.entries(totals).map(([currency, cents]) => esc(money(cents / 100, currency))).join('<br>') + '</td><td colspan="4"></td></tr>' : "";
  }

  function actionLane(item) {
    return item.manual ? "手工待办" : (actionLanes[item.type]?.[0] || "其他");
  }

  function actionTab(item) {
    return actionLanes[item.type]?.[1] || "总览";
  }

  function taskDueLabel(date, today) {
    const delta = Math.round((Date.parse(date + "T00:00:00Z") - Date.parse(today + "T00:00:00Z")) / 86400000);
    if (delta === 0) return "今天";
    if (delta === 1) return "明天";
    if (delta > 1 && delta < 7) return "周" + "日一二三四五六"[new Date(date + "T00:00:00Z").getUTCDay()];
    return Number(date.slice(5, 7)) + " 月 " + Number(date.slice(8, 10)) + " 日";
  }

  function renderWorkList() {
    renderResiduals();
    const actions = erpWorkspace?.actions || [];
    const lanes = ["", "设备", "发货", "验收", "财务", "手工待办"];
    $("erpWorkFilters").innerHTML = lanes.map((lane) => filterTab("data-work-lane", lane, lane || "全部待办",
      lane ? actions.filter((item) => actionLane(item) === lane).length : actions.length, lane === workLane)).join("");
    const today = erpWorkspace.as_of;
    const todayDate = new Date(today + "T00:00:00Z");
    const weekDaysLeft = (7 - todayDate.getUTCDay()) % 7;
    const groups = { "已逾期": [], "今天": [], "明天": [], "本周": [], "之后": [], "无截止日": [] };
    for (const item of actions) {
      if (workLane && actionLane(item) !== workLane) continue;
      const date = item.due_date;
      const delta = date ? Math.round((Date.parse(date + "T00:00:00Z") - todayDate.getTime()) / 86400000) : null;
      const group = !date ? "无截止日" : delta < 0 ? "已逾期" : delta === 0 ? "今天" : delta === 1 ? "明天" : delta <= weekDaysLeft ? "本周" : "之后";
      groups[group].push(item);
    }
    $("erpWorkList").innerHTML = Object.entries(groups).filter(([, items]) => items.length).map(([label, items]) =>
      '<section class="erp-work-group"><h3><span>' + label + '</span><small>' + items.length + '</small></h3>' +
      items.map((x) => {
        const context = [x.job, x.customer, x.detail].filter(Boolean).join(" · ");
        const taskTitle = x.job
          ? '<button class="erp-text-button" data-job="' + esc(x.job) + '" data-archive-tab="' + esc(actionTab(x)) + '">' + esc(x.title) + '</button>'
          : '<strong>' + esc(x.title) + '</strong>';
        const tools = x.manual ? '<div class="erp-work-tools"><button data-work-postpone="' + esc(x.source_id) +
          '">延期</button><button data-work-complete="' + esc(x.source_id) + '">完成</button></div>' : "";
        return '<div class="erp-work-row"><i class="erp-priority ' + esc(x.priority) + '" aria-hidden="true"></i><div>' +
          taskTitle + '<small class="erp-row-meta">' + esc(context) + '</small></div><span class="erp-work-context">' +
          (x.amount ? esc(money(x.amount, x.currency)) : "") + '</span><div class="erp-task-date' + (x.due_date && x.due_date <= today ? ' hot' : '') + '">' +
          (x.due_date ? '<time datetime="' + esc(x.due_date) + '">' + esc(taskDueLabel(x.due_date, today)) + '</time>' : "") +
          tools + '</div><span class="erp-task-arrow" aria-hidden="true">›</span></div>';
      }).join("") + '</section>').join("") || '<p class="erp-table-empty">暂无待办</p>';
  }

  function buildOrderEvents() {
    const contracts = new Map((state.data["合同订单"] || []).map((row) => [s(row["JOB No"]), row]));
    return new Map(snapshots().map((order) => {
      const events = (order.document_flow?.nodes || []).filter((node) => flowTabs[node.type]).map((node) => {
        const raw = node.type === "order" ? contracts.get(order.job)?.["合同生效日"] : node.date;
        return { order, node, date: parseDateInput(raw).value };
      }).filter((entry) => entry.date);
      events.sort((a, b) => b.date.localeCompare(a.date));
      return [order.job, events];
    }));
  }

  function renderActivity() {
    const recent = [...orderEvents.values()].flat().filter((entry) => entry.date <= erpWorkspace.as_of);
    recent.sort((a, b) => b.date.localeCompare(a.date) || b.order.job.localeCompare(a.order.job));
    $("erpActivityList").innerHTML = recent.slice(0, 8).map(({ order, node, date }) =>
      '<button class="erp-activity-row" data-job="' + esc(order.job) + '" data-archive-tab="' + flowTabs[node.type] +
      '"><time datetime="' + date + '">' + date.slice(5) + '</time><span><span class="erp-activity-line"><b>' + flowLabels[node.type] +
      '</b><span class="erp-activity-amount">' + (node.amount ? esc(money(node.amount, order.currency)) : "") +
      '</span></span><small class="erp-row-meta">' + esc([order.job, order.customer, node.type === "order" ? "" : node.label].filter(Boolean).join(" · ")) +
      '</small></span></button>').join("") || '<p class="erp-table-empty">暂无近期业务记录</p>';
  }

  function renderResiduals() {
    const rows = erpWorkspace.residuals || [];
    const currencies = new Map(snapshots().map(order => [order.job, order.currency]));
    const totals = {};
    for (const row of rows) {
      const code = currencies.get(row.job) || "RMB";
      totals[code] = (totals[code] || 0) + row.amount;
    }
    const jobs = [...new Set(rows.map(row => row.job))];
    $("erpResiduals").innerHTML = rows.length && (!workLane || workLane === "财务")
      ? '<details class="erp-residuals" open><summary>' + rows.length + ' 笔尾差待核对 · ' +
        esc(formatAmounts(totals)) + '</summary>' + jobs.map(job => {
          const items = rows.filter(r => r.job === job);
          const actionable = items.some(r => r.key);
          return '<div class="tail-line"><button class="erp-text-button" data-job="' + esc(job) + '">' +
            esc(job) + '</button><span>' + items.map(r => esc([r.batch, r.kind, money(r.amount, currencies.get(job)),
            r.status || "合同分摊差异"].join(" · "))).join("<br>") + '</span>' +
            (actionable ? '<button data-tail-job="' + esc(job) + '">处理尾差</button>' : '需核对原单') + '</div>';
        }).join("") + '</details>' : "";
  }

  function handleTail(event) {
    const button = event.target.closest("[data-tail-job]");
    if (!button) return false;
    window.ResidualUI.open(button.dataset.tailJob, erpWorkspace, refreshErpWorkspace);
    return true;
  }

  $("erpResiduals").addEventListener("click", event => {
    if (!handleTail(event)) openFromRows(event, "erpResiduals", "应收");
  });

  function renderDashboard() {
    if (!erpWorkspace) return;
    const k = erpWorkspace.kpis;
    const openEntries = Object.entries(k.open_amounts || {});
    const unknown = erpWorkspace.finance.rows.filter(row => row.amount == null).length;
    const receivableValue = unknown && !openEntries.length ? "金额待定" : openEntries.length ? money(openEntries[0][1], openEntries[0][0]) : money(0, "RMB");
    const receivableSub = unknown ? "另有 " + unknown + " 笔金额待定" : "查看应收与现金流";
    const kpis = [
      ["订单", k.orders, "全部订单", "orders", ""],
      ["待办事项", k.action_count, k.high_action_count + " 项高优先级", "work", k.high_action_count ? "danger" : ""],
      ["待发货", k.pending_ship_orders, "尚未完成出货的订单", "ship", ""],
      ["待验收", k.pending_accept_devices + " 台", "已发货未验收设备", "accept", ""],
      [unknown ? "已知应收" : "应收", openEntries.length > 1 ? formatAmounts(k.open_amounts) : receivableValue, receivableSub, "finance", ""]
    ];
    $("erpKpis").innerHTML = kpis.map(([label, value, sub, target, tone]) =>
      '<button class="erp-kpi ' + tone + '" data-kpi="' + target + '"><span class="label">' + label +
      '</span><span class="value">' + esc(value).replaceAll(" / ", "<br>") + '</span><span class="sub">' + esc(sub) + '</span></button>').join("");
    renderWorkList();
    renderActivity();
  }

  const DETAIL_TABS = ["总览", "设备", "发货", "验收", "开票", "回款", "应收", "付款条件", "审计"];

  function detailTable(table, fields, job, records = recordsFor(table, job)) {
    const rows = records.filter((row) => !["开票记录", "回款记录"].includes(table) || !isBlankTransaction(table, row));
    if (!rows.length) return '<div class="erp-empty-state" style="min-height:140px"><b>暂无记录</b></div>';
    return '<div class="erp-detail-table-wrap"><table class="erp-detail-table"><thead><tr>' +
      fields.map(function (field) { return '<th>' + esc(field) + '</th>'; }).join("") +
      '</tr></thead><tbody>' + rows.map(function (row) {
        return '<tr>' + fields.map(function (field) {
          const value = row[field];
          const text = value === null || value === undefined || value === "" ? "—" : String(value);
          return '<td>' + esc(text) + '</td>';
        }).join("") + '</tr>';
      }).join("") + '</tbody></table></div>';
  }

  function renderFlow(flow, currency) {
    const nodes = flow?.nodes || [];
    const edges = flow?.edges || [];
    if (!nodes.length) return '<span class="muted">暂无业务流数据</span>';
    const labels = { quote: "报价", order: "订单", shipment: "发货", invoice: "开票", payment: "回款" };
    const byId = Object.fromEntries(nodes.map(function (node) { return [node.id, node]; }));
    const card = function (node) {
      if (!node) return "";
      const meta = [node.date, node.count ? node.count + "台" : "", node.amount ? money(node.amount, currency || "RMB") : ""].filter(Boolean).join(" · ");
      return '<div class="erp-flow-node"><b>' + esc(labels[node.type] || node.type) + ' · ' + esc(node.label) +
        '</b><small>' + esc(meta || " ") + '</small></div>';
    };
    if (!edges.length) return '<div class="erp-flow-line">' + nodes.map(card).join('<div class="erp-flow-arrow">→</div>') + '</div>';
    return edges.map(function (edge) {
      return '<div class="erp-flow-line">' + card(byId[edge.from]) + '<div class="erp-flow-arrow">→</div>' +
        card(byId[edge.to]) + '</div>';
    }).join("");
  }

  function detailBody(x) {
    const job = x.job;
    if (selectedDetailTab === "设备") {
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>设备台账</h3><button data-erp-open="设备台账">打开设备台账</button></div>' +
        detailTable("设备台账", ["设备型号", "製造番号", "機番", "PO No", "发货批次", "验收状态", "质保开始日", "质保结束日"], job) + '</div>';
    }
    if (selectedDetailTab === "验收") {
      const devices = recordsFor("设备台账", job);
      const batches = x.acceptance || [];
      const showAll = acceptanceFilter === "all" || !batches.length;
      const batch = batches.find(item => "batch:" + item.batch === acceptanceFilter);
      const pending = new Set(batches.map(item => item.batch));
      const visible = showAll ? devices : devices.filter(device =>
        pending.has(s(device["发货批次"])) && (!batch || batch.batch === s(device["发货批次"])) &&
        s(device["验收状态"]) !== "已验收" && !s(device["质保开始日"]));
      const options = [["pending", "待验收 " + x.pending_accept + " 台"], ["all", "全部 " + devices.length + " 台"],
        ...batches.map(item => ["batch:" + item.batch, item.batch + " · " + item.count + " 台 · " + item.days + " 天"])];
      const filter = showAll ? "all" : batch ? acceptanceFilter : "pending";
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>验收记录</h3>' +
        (batches.length ? '<select id="erpAcceptanceFilter" aria-label="验收范围">' + options.map(([value, label]) =>
          '<option value="' + esc(value) + '"' + (filter === value ? " selected" : "") + '>' + esc(label) + '</option>').join("") + '</select>' : "") +
        '<button data-erp-open="设备台账">打开设备台账</button></div>' +
        (batches.length ? '<div class="erp-scope">' + batches.map(item =>
          esc(item.batch + " 批 · " + item.count + " 台 · " + item.date + " 发货 · " + item.days + " 天")).join("　 /　 ") + '</div>' : "") +
        detailTable("设备台账", ["设备型号", "製造番号", "发货批次", "签收日", "验收状态", "质保开始日", "质保结束日"], job, visible) + '</div>';
    }
    if (selectedDetailTab === "发货") {
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>发货批次</h3><button data-erp-open="发货批次">打开发货批次</button></div>' +
        detailTable("发货批次", ["发货批次", "出荷日", "台数", "未税合计", "含税合计", "覆盖製造番号"], job) + '</div>';
    }
    if (selectedDetailTab === "开票") {
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>开票记录</h3><button data-erp-open="开票记录">打开开票记录</button></div>' +
        detailTable("开票记录", ["款类", "开票日", "含税金额", "应收回款日", "回款状态", "覆盖批次"], job) + '</div>';
    }
    if (selectedDetailTab === "回款") {
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>回款记录</h3><button data-erp-open="回款记录">打开回款记录</button></div>' +
        detailTable("回款记录", ["款类", "回款日", "含税金额", "对应应收回款日", "是否超期", "覆盖批次"], job) + '</div>';
    }
    if (selectedDetailTab === "应收") {
      const rows = (erpWorkspace.finance?.rows || []).filter((row) => row.job === job).map((row) =>
        '<tr><td>' + esc(row["款类"] || "—") + '</td><td>' + esc(row["批次"] || "—") + '</td><td>' +
        esc(row.overdue_adjusted ? row.due_date + " · 手动不逾期" : (row.days == null ? (row.due_date ? "暂定 " + row.due_date : "待确认") : (row.due_date || "—"))) + '</td><td>' + esc(money(row.amount, row.currency)) +
        '</td><td>' + esc(row["未回收原因"] || "—") + '</td></tr>').join("");
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>应收明细</h3><button data-erp-open="回款记录">打开回款记录</button></div>' +
        (rows ? '<div class="erp-detail-table-wrap"><table class="erp-detail-table"><thead><tr><th>款类</th><th>发货批次</th><th>到期日</th>' +
          '<th>待回款</th><th>未回收原因</th></tr></thead><tbody>' + rows + '</tbody></table></div>' :
          '<p class="erp-table-empty">当前订单暂无应收明细</p>') + '</div>';
    }
    if (selectedDetailTab === "付款条件") {
      return '<div class="erp-detail-section"><div class="erp-card-head"><h3>付款条件</h3><button data-order-edit="付款条件">编辑付款条件</button></div>' +
        detailTable("付款条件", ["款类", "比例%", "账期天数", "触发条件", "说明"], job) + '</div>';
    }
    if (selectedDetailTab === "审计") {
      return '<div class="erp-detail-section"><h3>订单审计</h3><div id="erpOrderAudit" class="muted">正在读取审计记录…</div></div>';
    }

    const order = recordsFor("合同订单", job)[0] || {};
    const actions = (erpWorkspace?.actions || []).filter(function (a) { return a.job === job; }).slice(0, 8);
    const events = orderEvents.get(job) || [];
    const timeline = events.map(({ node, date }) =>
      '<tr><td>' + date + '</td><td><button class="erp-text-button" data-detail-tab="' + flowTabs[node.type] +
      '">' + (node.type === "shipment" && date > erpWorkspace.as_of ? "计划出货" : flowLabels[node.type]) +
      '</button></td><td>' + esc(node.label) + '</td><td>' +
      (node.amount == null ? "—" : esc(money(node.amount, x.currency))) + '</td></tr>').join("");
    return '<div class="erp-detail-section"><h3>业务记录</h3>' + (timeline ?
      '<div class="erp-detail-table-wrap"><table class="erp-detail-table"><thead><tr><th>日期</th><th>事项</th><th>单据</th><th>金额</th></tr></thead><tbody>' +
      timeline + '</tbody></table></div>' : '<p class="erp-table-empty">暂无业务记录</p>') + '</div>' +
      '<details class="erp-detail-section"><summary>单据关联</summary><div class="erp-flow-lanes">' + renderFlow(x.document_flow, x.currency) + '</div></details>' +
      '<div class="erp-detail-section"><h3>当前行动</h3>' +
      (actions.length ? actions.map(function (a) {
        return '<div class="erp-attention-row" data-job="' + esc(job) + '"><span class="risk ' + esc(a.priority) + '">' +
          (a.priority === "high" ? "高" : a.priority === "low" ? "低" : "中") + '</span><span><b>' + esc(a.title) +
          '</b>' + (a.detail ? ' · ' + esc(a.detail) : '') + '</span><span>' + esc(a.due_date || "") + '</span></div>';
      }).join("") : '<span class="muted">暂无需要处理的异常。</span>') + '</div>' +
      '<div class="erp-detail-section"><div class="erp-card-head"><h3>订单信息</h3><button data-add-work="' + esc(job) + '">＋ 新建待办</button></div>' +
      '<dl class="erp-order-fields">' + fieldsOf("合同订单").map(function (field) {
        return '<div><dt>' + esc(field.name) + '</dt><dd>' + esc(s(order[field.name]) || "—") + '</dd></div>';
      }).join("") + '</dl></div>';
  }

  async function renderOrderAudit(job) {
    const box = $("erpOrderAudit");
    if (!box || selectedDetailTab !== "审计") return;
    try {
      const result = await call("get_audit_events", { job_no: job }, 100);
      const changes = [];
      for (const event of (result.events || [])) {
        for (const change of (event.changes || [])) {
          changes.push({ event: event, change: change });
          if (changes.length >= 40) break;
        }
        if (changes.length >= 40) break;
      }
      box.innerHTML = changes.length ? '<div class="erp-detail-table-wrap"><table class="erp-detail-table"><thead><tr><th>时间</th><th>操作人</th><th>对象</th><th>变更</th></tr></thead><tbody>' +
        changes.map(function (item) {
          const c = item.change, e = item.event;
          return '<tr><td>' + esc((e.created_at || "").replace("T", " ")) + '</td><td>' + esc(e.operator_name || "") +
            '</td><td>' + esc(c.table_name + (c.field_name ? " · " + c.field_name : "")) + '</td><td>' +
            esc(String(c.old_value ?? "—")) + ' → ' + esc(String(c.new_value ?? "—")) + '</td></tr>';
        }).join("") + '</tbody></table></div>' : '<span class="muted">暂无审计记录</span>';
    } catch (error) {
      box.textContent = String(error);
    }
  }

  function renderOrderDetail(job) {
    const x = snapshots().find((order) => order.job === job);
    if (!x) return;
    const life = [["受注", "总览"], ["生产", "设备"], ["出货", "发货"], ["验收", "验收"], ["开票", "开票"], ["回款", "回款"]];
    const countInvoices = recordsFor("开票记录", job).filter((row) => !isBlankTransaction("开票记录", row)).length;
    const countPayments = recordsFor("回款记录", job).filter((row) => !isBlankTransaction("回款记录", row)).length;
    const links = [
      ["设备台账", x.device_count],
      ["发货批次", recordsFor("发货批次", job).length],
      ["开票记录", countInvoices],
      ["回款记录", countPayments],
      ["报价单", x.source_quote_no || (x.source_quote_id ? "来源报价" : "")]
    ];
    const related = links.filter(([label, value]) => value || label !== "报价单").map(([label, value]) =>
      '<button data-erp-open="' + label + '"><span>' + label + '</span><b>' + esc(value) + '</b></button>').join("");
    const tabs = DETAIL_TABS.map((name) =>
      '<button class="erp-detail-tab ' + (selectedDetailTab === name ? "active" : "") + '" data-detail-tab="' +
      esc(name) + '" aria-pressed="' + (selectedDetailTab === name) + '">' + esc(name) + (name === "验收" ? " · " + x.pending_accept : "") + '</button>').join("");
    const next = nextActions.get(job);
    const nextTab = next && actionTab(next);
    const metrics = [
      ["订单未税金额", x.total_untaxed], ["已开票", x.invoice_amount], ["已回款", x.paid_amount], ["待回款", x.outstanding]
    ];
    $("erpOrderDetail").innerHTML =
      '<div class="erp-detail-head"><div class="erp-detail-title"><div><h2 tabindex="-1">' + esc(x.customer || job) +
      '</h2><div class="erp-detail-sub"><b class="erp-job">' + esc(job) + '</b>' +
      esc([x.content, x.salesperson].filter(Boolean).map((item) => " · " + item).join("")) +
      '</div></div><span class="risk ' + esc(x.risk_level) + '">' + esc(x.risk_label) + '</span></div>' +
      '<div class="erp-related">' + related + '</div></div>' +
      (next ? '<div class="erp-next-action"><span>下一步</span><strong>' + esc(next.title) + '</strong>' +
        (nextTab === "总览" ? "" : '<button data-detail-tab="' + nextTab + '">查看相关记录</button>') + '</div>' : "") +
      '<div class="erp-detail-metrics">' + metrics.map(([label, value]) =>
        '<div class="erp-detail-metric"><span>' + label + '</span><b>' + esc(money(value, x.currency)) + '</b></div>').join("") + '</div>' +
      (window.ResidualUI?.banner(x, erpWorkspace) || "") +
      '<div class="erp-lifecycle" role="group" aria-label="按业务环节查看记录">' + life.map(([name, tab], i) => {
        const phase = i < x.stage_index ? "done" : i === x.stage_index ? "current" : "";
        return '<button class="erp-life-step ' + phase + '" data-detail-tab="' + tab + '" aria-pressed="' +
          (selectedDetailTab === tab) + '"' + (phase === "current" ? ' aria-current="step"' : "") + '>' + name + '</button>';
      }).join("") + '</div><div class="erp-detail-tabs" role="group" aria-label="订单记录">' + tabs +
      '</div><div id="erpOrderDetailBody">' + detailBody(x) + '</div>';
    if (selectedDetailTab === "审计") renderOrderAudit(job);
  }

  function renderOrderCenter() {
    if (!erpWorkspace) return;
    renderOrderList();
    if (selectedJob && !snapshots().some((order) => order.job === selectedJob)) {
      selectedJob = "";
      orderOrigin = null;
      if (currentView === "订单中心") renderLocation();
    }
    $("erpOrderListPage").classList.toggle("hidden", !!selectedJob);
    $("erpOrderArchivePage").classList.toggle("hidden", !selectedJob);
    const queue = archiveQueue();
    const index = queue.indexOf(selectedJob);
    $("erpOrderPosition").textContent = (index + 1) + " / " + queue.length;
    $("erpPrevOrder").disabled = index <= 0;
    $("erpNextOrder").disabled = index < 0 || index >= queue.length - 1;
    const hasOrder = !!selectedOrder();
    $("erpOrderEdit").disabled = !hasOrder;
    $("erpOrderDelete").disabled = !hasOrder;
    if (selectedJob) renderOrderDetail(selectedJob);
  }

  function archiveQueue() {
    if (!selectedJob || !orderOrigin) return [];
    const existing = new Set(snapshots().map((order) => order.job));
    const queue = orderOrigin.jobs.filter((job) => existing.has(job));
    return queue.includes(selectedJob) ? queue : [selectedJob];
  }

  function stepOrder(direction, focus = true) {
    const queue = archiveQueue();
    const job = queue[queue.indexOf(selectedJob) + direction];
    if (!job) return;
    acceptanceFilter = "pending";
    selectedJob = job;
    renderOrderCenter();
    renderLocation();
    main.scrollTop = 0;
    if (focus) $("erpOrderDetail").querySelector("h2")?.focus({ preventScroll: true });
  }

  function selectedOrder() {
    return selectedJob ? (state.data?.["合同订单"] || []).find(function (row) {
      return s(row["JOB No"]) === selectedJob;
    }) : null;
  }

  function editSelectedOrder(table = "合同订单") {
    const order = selectedOrder();
    if (!order) { toast("请先选择订单", "error"); return; }
    openEntryModal(table, { job: s(order["JOB No"]), returnToOrder: true });
  }

  function deleteSelectedOrder() {
    const order = selectedOrder();
    if (!order) { toast("请先选择订单", "error"); return; }
    const index = state.data["合同订单"].indexOf(order);
    if (tryCascadeDelete([index])) refreshErpWorkspace();
  }

  function openOrder(job, detailTab = "总览", jobs = [job], container = "") {
    if (!snapshots().some((order) => order.job === job)) return;
    if (currentView !== "订单中心" || !selectedJob) {
      orderOrigin = { view: currentView, jobs: [...new Set(jobs)], scroll: main.scrollTop, innerScroll: $(container)?.scrollTop || 0, job, container };
    }
    acceptanceFilter = "pending";
    selectedJob = job;
    selectedDetailTab = detailTab;
    window.switchTab("订单中心");
    main.scrollTop = 0;
    $("erpOrderDetail").querySelector("h2")?.focus({ preventScroll: true });
  }

  function returnToOrigin() {
    const origin = orderOrigin;
    selectedJob = "";
    orderOrigin = null;
    navigateView(origin?.view || "订单中心");
    if (origin) {
      main.scrollTop = origin.scroll;
      if (origin.container) $(origin.container).scrollTop = origin.innerScroll;
      const control = origin.container && Array.from($(origin.container).querySelectorAll("button[data-job]"))
        .find((button) => button.dataset.job === origin.job);
      (control || $("erpLocation").querySelector("strong"))?.focus({ preventScroll: true });
    }
  }

  window.focusErpOrder = async function (job, detailTab = "总览") {
    await refreshErpWorkspace();
    openOrder(job, detailTab, visibleOrders.map((order) => order.job), "erpOrderRows");
  };

  function buildSearchRecords() {
    const orders = new Map(snapshots().map((order) => [order.job, order]));
    const records = [];
    for (const x of orders.values()) {
      records.push({ job: x.job, tab: "总览", order: x, label: x.content, po: "", text: orderSearchText(x) });
    }
    const tables = [
      ["设备台账", "设备", ["製造番号", "機番", "PO No", "设备型号"]],
      ["发货批次", "发货", ["发货批次", "覆盖製造番号"]],
      ["开票记录", "开票", ["款类", "开票日", "覆盖批次"]],
      ["回款记录", "回款", ["款类", "回款日", "覆盖批次"]]
    ];
    for (const [table, tab, fields] of tables) {
      for (const row of state.data[table] || []) {
        const job = s(row["JOB No"]);
        const order = orders.get(job);
        if (!order || (["开票", "回款"].includes(tab) && isBlankTransaction(table, row))) continue;
        const label = fields.map((field) => s(row[field])).filter(Boolean).join(" · ");
        if (label) records.push({ job, tab, order, label, po: s(row["PO No"]).toLowerCase(), text: label.toLowerCase() });
      }
    }
    return records;
  }

  function globalMatches(query) {
    const q = query.toLowerCase();
    const found = new Map();
    for (const record of searchRecords) {
      const key = JSON.stringify([record.job, record.tab]);
      if (record.text.includes(q) && !found.has(key)) found.set(key, record);

    }
    return [...found.values()];
  }

  function sumBucketAmounts(buckets) {
    const totals = {};
    for (const bucket of buckets || []) {
      for (const [currency, amount] of Object.entries(bucket.amounts || {})) {
        totals[currency] = (totals[currency] || 0) + Number(amount || 0);
      }
    }
    return totals;
  }

  function bucketHtml(bucket, kind) {
    return '<button type="button" aria-pressed="' + (selectedFinanceBucket === kind + "::" + bucket.bucket) + '" class="erp-bucket-row ' + (selectedFinanceBucket === kind + "::" + bucket.bucket ? "active" : "") +
      '" data-finance-kind="' + esc(kind) + '" data-finance-bucket="' + esc(bucket.bucket) + '">' +
      '<b>' + esc(bucket.bucket) + '</b><span>' + bucket.count + ' 笔</span><span class="erp-bucket-amounts">' +
      Object.entries(bucket.amounts || {}).map(function (entry) {
        return '<b>' + money(entry[1], entry[0]) + '</b>';
      }).join("") + (bucket.count && !Object.keys(bucket.amounts).length ? "金额待定" : "") + '</span></button>';
  }

  function filteredFinance(finance, query) {
    const q = s(query).toLowerCase();
    const matches = (row) => q === "金额待定" ? row.amount == null : !q || [row.job, row.customer, row["款类"], row["批次"], row["未回收原因"]].join(" ").toLowerCase().includes(q);
    const amounts = (rows) => {
      const totals = {};
      for (const row of rows) {
        if (row.amount === null || row.amount === undefined) continue;
        totals[row.currency] = (totals[row.currency] || 0) + Math.round(Number(row.amount) * 100);
      }
      for (const currency of Object.keys(totals)) totals[currency] /= 100;
      return totals;
    };
    const filterBuckets = (buckets) => (buckets || []).map((bucket) => {
      const rows = (bucket.rows || []).filter(matches);
      return { ...bucket, rows, count: rows.length, amounts: amounts(rows) };
    });
    const rows = (finance.rows || []).filter(matches);
    const aging = filterBuckets(finance.aging);
    const forecast = filterBuckets(finance.forecast);
    return { ...finance, rows, aging, forecast, open_amounts: amounts(rows),
      overdue_amounts: amounts(forecast.find((bucket) => bucket.bucket === "已逾期")?.rows || []) };
  }

  function financeRowsForView(finance) {
    if (!finance) return [];
    let rows = finance.rows || [];
    if (selectedFinanceBucket) {
      const [kind, bucketName] = selectedFinanceBucket.split("::");
      const bucket = (finance[kind] || []).find(function (x) { return x.bucket === bucketName; });
      rows = bucket?.rows || [];
    }
    return rows;
  }

  function renderFinance() {
    if (!$("erpFinanceKpis") || !erpWorkspace) return;
    const query = s($("erpFinanceFilter")?.value);
    const finance = filteredFinance(erpWorkspace.finance || {}, query);
    const due30 = sumBucketAmounts((finance.forecast || []).filter(function (x) {
      return x.bucket === "0-7天" || x.bucket === "8-30天";
    }));
    const confirm = (finance.aging || []).find(function (x) { return x.bucket === "待确认"; });
    const unknown = finance.rows.filter(row => row.amount == null);
    const known = finance.rows.length - unknown.length;
    const scope = query ? "关键词匹配" : "全库";
    const missing = unknown.length ? "另有 " + unknown.length + " 笔金额待定" : "金额已确定";
    $("erpFinanceDate").textContent = tr("数据日期") + "　" + erpWorkspace.as_of;
    const kpis = [
      ["已知应收金额", known ? formatAmounts(finance.open_amounts) : unknown.length ? "金额待定" : "无记录",
        scope + " · " + (finance.rows.length ? missing : "无匹配")],
      ["已逾期", known ? formatAmounts(finance.overdue_amounts) : "—", known ? "优先跟进" : "暂无可计算金额"],
      ["30天内预计回款", known ? formatAmounts(due30) : "—", known ? "未来现金流" : "暂无可计算金额"],
      ["待确认", (confirm?.count || 0) + " 笔", "金额、日期或付款条件待确认"],
      ["应收明细", finance.rows.length + " 笔", "选择分组查看明细"]
    ];
    $("erpFinanceKpis").innerHTML = kpis.map(([label, value, sub], i) => {
      const danger = i === 1 && Object.values(finance.overdue_amounts || {}).some(Number);
      return '<div class="erp-kpi' + (danger ? ' danger' : '') + '"><div class="label">' + esc(label) +
        '</div><div class="value">' + esc(value).replaceAll(" / ", "<br>") + '</div><div class="sub">' + esc(sub) + '</div></div>';
    }).join("");
    $("erpAging").innerHTML = (finance.aging || []).map(function (x) { return bucketHtml(x, "aging"); }).join("");
    $("erpForecast").innerHTML = (finance.forecast || []).map(function (x) { return bucketHtml(x, "forecast"); }).join("");
    const rows = financeRowsForView(finance);
    const [kind, name] = selectedFinanceBucket.split("::");
    const bucket = finance[kind]?.find(item => item.bucket === name);
    const notices = [];
    if (unknown.length) {
      notices.push('<div class="erp-scope">' + esc(unknown.length === 1 ?
        unknown[0].job + " · " + unknown[0]["未回收原因"] : unknown.length + " 笔金额待定") +
        '，未计入金额合计。<button id="erpUnknown">查看待定款项</button></div>');
    }
    if (bucket) {
      const amount = Object.keys(bucket.amounts).length ? formatAmounts(bucket.amounts) : rows.length ? "金额待定" : "—";
      notices.push('<div class="erp-scope"><b>' + esc(name) + '</b> · ' + rows.length + ' 笔 · 已知金额 ' +
        esc(amount) + '<button id="erpJump">查看明细 ↓</button></div>');
    }
    $("erpFinanceScope").innerHTML = notices.join("");
    $("erpFinanceCount").textContent = (name || "全部") + " · " + rows.length + " 笔";
    $("erpFinanceRows").innerHTML = rows.length ? rows.map(function (row) {
      const overdue = Number(row.days) < 0;
      return '<div class="erp-finance-row" data-job="' + esc(row.job) + '">' +
        '<button class="erp-text-button erp-job" data-job="' + esc(row.job) + '">' + esc(row.job) + '</button><span>' + esc(row.customer) + '</span><span>' + esc(row["款类"] || "—") +
        '</span><span>' + esc(row["批次"] || "—") +
        (row["款类"] === "验收款" && row["覆盖製造番号"] ? '<small title="' + esc(row["覆盖製造番号"]) + '">' +
          esc(row["开票日期"] ? "开票 " + row["开票日期"] : "未开票") + '</small>' : '') + '</span><span class="amount">' + money(row.amount, row.currency) +
        '</span><span class="' + (overdue ? "overdue" : "") + '">' + esc((row.days === null && row.due_date && !row.overdue_adjusted ? "暂定 " : "") + (row.due_date || "待确认")) +
        (row.overdue_adjusted ? ' · <span title="' + esc(row["未回收原因"]) + '">手动不逾期</span>' :
          row.days === null ? '<small>' + esc(row["未回收原因"]) + '</small>' +
            (row.amount == null ? '<button class="erp-text-button" data-terms="' + esc(row.job) + '">查看付款条件 →</button>' : "") : " · " + (row.days < 0 ? "逾期" + Math.abs(row.days) + "天" : row.days + "天")) +
        '</span></div>';
    }).join("") : '<div class="erp-empty-state" style="min-height:160px"><b>当前筛选没有应收明细</b></div>';
  }

  async function loadMasterData(force) {
    if (erpMasterData && !force) { renderMasterData(); return; }
    try {
      erpMasterData = await call("list_master_data");
      renderMasterData();
      if (window.I18N?.apply) window.I18N.apply($("panel-主数据"));
    } catch (error) {
      toast(String(error), "error");
    }
  }

  function syncMasterDatalists() {
    if (!erpMasterData) return;
    const append = function (id, values) {
      const list = $(id);
      if (!list) return;
      const existing = new Set([...list.querySelectorAll("option")].map(function (o) { return o.value; }));
      for (const value of values.filter(Boolean)) {
        if (existing.has(value)) continue;
        list.insertAdjacentHTML("beforeend", '<option value="' + esc(value) + '">');
        existing.add(value);
      }
    };
    append("dlCustomer", (erpMasterData.customers || []).map(function (x) { return x.name; }));
    append("dlModel", (erpMasterData.models || []).map(function (x) { return x.model; }));
    append("dlAssist", (erpMasterData.customers || []).map(function (x) { return x.salesperson; }));
    append("dlShipTo", (erpMasterData.customers || []).map(function (x) { return x.ship_to; }));
  }

  function renderMasterData() {
    if (!erpMasterData || !$("erpMasterStats")) return;
    if (currentView !== "主数据") return syncMasterDatalists();
    const customers = erpMasterData.customers || [];
    const models = erpMasterData.models || [];
    const templates = erpMasterData.payment_templates || [];
    const persistedCustomers = customers.filter(function (x) { return !x.inferred; }).length;
    const persistedModels = models.filter(function (x) { return !x.inferred; }).length;
    const stats = [
      ["客户", customers.length, persistedCustomers + " 已标准化"],
      ["设备型号", models.length, persistedModels + " 已标准化"],
      ["联系人", (erpMasterData.contacts || []).length, "客户联系人"],
      ["付款模板", templates.length, "可复用条款"]
    ];
    $("erpMasterStats").innerHTML = stats.map(function (x) {
      return '<div class="erp-kpi"><div class="label">' + x[0] + '</div><div class="value">' + x[1] +
        '</div><div class="sub">' + x[2] + '</div></div>';
    }).join("");
    $("erpCustomerMaster").innerHTML = customers.map(function (x) {
      return '<div class="erp-master-row ' + (x.inferred ? "inferred" : "") + '" data-master-kind="customer" data-master-id="' +
        esc(x.customer_id) + '"><span><b>' + esc(x.name) + '</b><small>' + esc([x.salesperson, x.currency, x.ship_to].filter(Boolean).join(" · ") || "尚未补充标准信息") +
        '</small></span><span class="tag">' + (x.inferred ? "历史值" : "已标准化") + '</span></div>';
    }).join("") || '<div class="erp-empty-state"><b>暂无客户</b></div>';
    $("erpContactMaster").innerHTML = (erpMasterData.contacts || []).map(function (x) {
      return '<div class="erp-master-row" data-master-kind="contact" data-master-id="' + esc(x.contact_id) +
        '"><span><b>' + esc(x.name) + '</b><small>' + esc([x.customer_name, x.title, x.email, x.phone].filter(Boolean).join(" · ")) +
        '</small></span><span class="tag">' + (Number(x.is_primary) ? "主要" : "联系人") + '</span></div>';
    }).join("") || '<div class="erp-empty-state"><b>暂无联系人</b></div>';
    $("erpModelMaster").innerHTML = models.map(function (x) {
      return '<div class="erp-master-row ' + (x.inferred ? "inferred" : "") + '" data-master-kind="model" data-master-id="' +
        esc(x.model_id) + '"><span><b>' + esc(x.model) + '</b><small>' + esc(x.description || x.unit || "台") +
        '</small></span><span class="tag">' + (x.inferred ? "历史值" : "已标准化") + '</span></div>';
    }).join("") || '<div class="erp-empty-state"><b>暂无型号</b></div>';
    $("erpPaymentMaster").innerHTML = templates.map(function (x) {
      return '<div class="erp-master-row" data-master-kind="payment_template" data-master-id="' + esc(x.template_id) +
        '"><span><b>' + esc(x.name) + '</b><small>' + esc(x.description || "付款条件模板") +
        '</small></span><span class="tag">' + ((x.items || []).length) + ' 条</span></div>';
    }).join("") || '<div class="erp-empty-state"><b>暂无付款条件模板</b></div>';
    syncMasterDatalists();
  }

  async function saveMaster(kind, existing) {
    existing = existing || {};
    const fields = {
      customer: [["name", "客户标准名称", "", true], ["currency", "默认币种", "RMB"], ["salesperson", "默认担当者"], ["ship_to", "默认送货地点"], ["address", "客户地址"], ["incoterm", "默认 Incoterm"]],
      contact: [["name", "联系人姓名", "", true], ["customer_name", "所属客户"], ["title", "职务"], ["email", "Email"], ["phone", "电话"], ["is_primary", "主要联系人", 0, false, "checkbox"]],
      model: [["model", "设备型号", "", true], ["description", "型号说明"], ["unit", "单位", "台"]],
      payment_template: [["name", "付款条件模板名称", "", true], ["description", "模板说明"], ["currency", "适用币种（留空=不限）"], ["rawLines", "模板条款（款类|比例|账期天数|触发条件|说明；每行一条）", "", false, "textarea"]]
    };
    const original = { ...existing, rawLines: (existing.items || []).map((item) =>
      [item.kind || "", item.ratio ?? 0, item.days ?? 0, item.trigger || "", item.description_zh || item.description || ""].join("|")).join("\n") };
    const persist = async (values) => {
      const { rawLines, ...formValues } = values;
      const record = { ...existing, ...formValues, active: 1 };
      if (kind === "contact") {
        const customer = (erpMasterData?.customers || []).find((x) => x.name === values.customer_name);
        record.customer_id = customer?.customer_id || "";
      } else if (kind === "payment_template") {
        record.items = rawLines.split(/[；;\n]+/).filter((line) => line.trim()).map((line, index) => {
          const parts = line.split("|").map((x) => x.trim());
          const ratio = Number(parts[1]), days = Number(parts[2]);
          if (!parts[0] || !parts[1] || parts[2] === undefined || parts[2] === "" ||
              !Number.isFinite(ratio) || ratio < 0 || ratio > 100 ||
              !Number.isInteger(days) || days < 0) {
            throw new Error("第 " + (index + 1) + " 条：请填写款类、0～100 的百分比和非负整数账期天数");
          }
          return { kind: parts[0], ratio, days, trigger: parts[3] || "", description_zh: parts[4] || "" };
        });
      }
      const result = await call("save_master_record", kind, record);
      applyBackendState({ revision: result.revision });
      erpMasterData = result.master_data;
      renderMasterData();
      toast("主数据已保存", "ok");
    };
    const values = await new Promise((resolve) => {
      let saving = false;
      const previousFocus = document.activeElement;
      const overlay = document.createElement("div");
      overlay.className = "modal-backdrop";
      overlay.setAttribute("role", "dialog");
      overlay.setAttribute("aria-modal", "true");
      overlay.tabIndex = -1;
      overlay.setAttribute("aria-label", tr("编辑主数据"));
      const formFields = fields[kind] || fields.payment_template;
      overlay.innerHTML = '<form class="modal-card entry-card"><div class="modal-head"><h3>' + tr("编辑主数据") +
        '</h3><button type="button" data-cancel>×</button></div><div class="modal-body"><div class="entry-grid">' +
        formFields.map(([key, label, fallback, required, type]) => {
          const value = original[key] ?? fallback ?? "";
          const attrs = ' name="' + key + '"' + (required ? ' required' : '');
          const control = type === "textarea" ? '<textarea rows="5"' + attrs + '>' + esc(value) + '</textarea>' :
            type === "checkbox" ? '<input type="checkbox"' + attrs + (Number(value) ? ' checked' : '') + '>' :
            '<input' + attrs + ' value="' + esc(value) + '"' + (key === "email" ? ' type="email"' : '') + '>';
          return '<label' + (type === "textarea" ? ' class="full"' : '') + '>' + esc(tr(label)) + control + '</label>';
        }).join("") + '</div></div><div class="modal-foot"><button type="button" data-cancel>' + tr("取消") +
        '</button><button type="submit" class="primary">' + tr("保存") + '</button></div></form>';
      const errorMessage = document.createElement("p");
      errorMessage.className = "error";
      errorMessage.setAttribute("role", "alert");
      overlay.querySelector(".modal-body").appendChild(errorMessage);
      const close = (result) => {
        if (saving) return;
        document.removeEventListener("keydown", escape);
        overlay.remove();
        previousFocus?.focus();
        resolve(result);
      };
      const escape = (event) => {
        if (event.key === "Escape") { event.preventDefault(); close(null); }
        if (event.key !== "Tab") return;
        const focusable = [...overlay.querySelectorAll("button:not(:disabled), input:not(:disabled), textarea:not(:disabled)")];
        const first = focusable[0], last = focusable[focusable.length - 1];
        if (!first) { event.preventDefault(); overlay.focus(); }
        else if (event.shiftKey && (document.activeElement === first || !overlay.contains(document.activeElement))) {
          event.preventDefault(); last.focus();
        } else if (!event.shiftKey && (document.activeElement === last || !overlay.contains(document.activeElement))) {
          event.preventDefault(); first.focus();
        }
      };
      overlay.querySelectorAll("[data-cancel]").forEach((button) => button.addEventListener("click", () => close(null)));
      overlay.querySelector("form").addEventListener("submit", async (event) => {
        event.preventDefault();
        if (saving) return;
        const values = {};
        for (const [key, , , , type] of formFields) {
          const input = overlay.querySelector('[name="' + key + '"]');
          values[key] = type === "checkbox" ? (input.checked ? 1 : 0) : input.value.trim();
        }
        saving = true;
        errorMessage.textContent = "";
        const controls = overlay.querySelectorAll("button, input, textarea");
        controls.forEach((control) => { control.disabled = true; });
        overlay.setAttribute("aria-busy", "true");
        overlay.focus();
        try {
          await persist(values);
          saving = false;
          close(values);
        } catch (error) {
          errorMessage.textContent = String(error);
        } finally {
          saving = false;
          controls.forEach((control) => { control.disabled = false; });
          overlay.removeAttribute("aria-busy");
          if (overlay.isConnected) overlay.querySelector("input")?.focus();
        }
      });
      document.addEventListener("keydown", escape);
      document.body.appendChild(overlay);
      overlay.querySelector("input")?.focus();
    });
    if (values === null) return;
  }

  function openWorkItem(job) {
    const select = $("workItemJob");
    const jobs = snapshots();
    select.innerHTML = '<option value="">不关联 JOB</option>' + jobs.map(function (x) {
      return '<option value="' + esc(x.job) + '">' + esc(x.job + " · " + x.customer) + '</option>';
    }).join("");
    select.value = job && jobs.some(function (x) { return x.job === job; }) ? job : "";
    $("workItemPriority").value = "medium";
    $("workItemTitle").value = "";
    setDateInputValue("workItemDue", "");
    $("workItemType").value = "follow_up";
    $("workItemNote").value = "";
    $("workItemModal").classList.remove("hidden");
    setTimeout(function () { $("workItemTitle").focus(); }, 0);
  }

  function closeWorkItem() {
    $("workItemModal").classList.add("hidden");
  }

  async function saveWorkItem() {
    const title = $("workItemTitle").value.trim();
    if (!title) return toast("待办标题不能为空", "error");
    try {
      const result = await call("save_work_item", {
        job_no: $("workItemJob").value,
        priority: $("workItemPriority").value,
        title: title,
        due_date: $("workItemDue").value,
        type: $("workItemType").value,
        note: $("workItemNote").value.trim(),
        status: "open"
      });
      applyBackendState({ revision: result.revision });
      closeWorkItem();
      await refreshErpWorkspace();
      toast("待办已创建", "ok");
    } catch (error) {
      toast(String(error), "error");
    }
  }

  function renderLocation() {
    const displayName = currentView === "财务驾驶舱" ? "应收与现金流" : currentView;
    const location = $("erpLocation");
    const archive = currentView === "订单中心" && !!selectedJob;
    const related = relatedView && currentView === relatedView.tab;
    const parent = archive ? '<button data-return="origin">' + esc(orderOrigin?.view || "订单中心") + '</button>' :
      related ? '<button data-return="archive">' + esc(selectedJob) + '</button>' : "";
    const asOf = erpWorkspace?.as_of || "";
    const weekDay = asOf ? "日一二三四五六"[new Date(asOf + "T00:00:00Z").getUTCDay()] : "";
    const date = currentView === "工作台" && asOf
      ? '<span class="erp-header-date">' + Number(asOf.slice(5, 7)) + ' 月 ' + Number(asOf.slice(8, 10)) + ' 日&nbsp;周' + weekDay + '</span>' : "";
    const markup = parent + (parent ? '<span aria-hidden="true">/</span>' : "") +
      '<strong tabindex="-1">' + esc(archive ? selectedJob : displayName) + '</strong>' + date;
    if (location.dataset.markup === markup) return;
    location.dataset.markup = markup;
    location.innerHTML = markup;
  }

  function markNav(view) {
    document.querySelectorAll(".erp-nav-item").forEach((button) => {
      const active = button.dataset.view === view;
      button.classList.toggle("active", active);
      if (active) button.setAttribute("aria-current", "page");
      else button.removeAttribute("aria-current");
    });
  }

  function clearRelatedView() {
    if (!relatedView) return;
    state.jobFilter = relatedView.jobFilter;
    state.customerFilter = relatedView.customerFilter;
    if (relatedView.tab !== "报价单") {
      state.filter = relatedView.filter;
      $("filterKeyword").value = relatedView.filter;
      if (relatedView.colFilters) state.colFilters[relatedView.tab] = relatedView.colFilters;
      else delete state.colFilters[relatedView.tab];
    }
    relatedView = null;
  }

  function navigateView(view) {
    clearRelatedView();
    selectedJob = "";
    orderOrigin = null;
    if (view === "跨表查询" || view === "设置") {
      currentView = view;
      if (view === "跨表查询") window.openQueryView();
      else window.openSettingsView();
      markNav(view);
      renderLocation();
      main.scrollTop = 0;
      return;
    }
    window.switchTab(view);
  }

  function openRelated(tab) {
    if (!selectedJob) return;
    const order = snapshots().find((row) => row.job === selectedJob);
    relatedView = { tab, jobFilter: state.jobFilter, customerFilter: state.customerFilter, scroll: main.scrollTop,
      filter: state.filter, colFilters: state.colFilters[tab] };
    if (tab !== "报价单") {
      state.jobFilter = new Set([selectedJob]);
      state.customerFilter = null;
      state.filter = "";
      $("filterKeyword").value = "";
      state.colFilters[tab] = {};
    }
    window.switchTab(tab);
    if (tab === "报价单") {
      if (order.source_quote_id) openQuotation(order.source_quote_id);
      else if (order.source_quote_no) {
        $("quoteSearch").value = order.source_quote_no;
        loadQuotations(order.source_quote_no);
      }
    }
  }

  window.switchTab = function (tab, bulk = false) {
    const orderTable = tab === "合同订单" || tab === "付款条件";
    bulk = orderTable && (bulk || (state.tab === tab && !$("erpOrderBulkHead").classList.contains("hidden")));
    if (orderTable && !bulk) {
      selectedDetailTab = tab === "付款条件" ? "付款条件" : "总览";
      tab = "订单中心";
    }
    if (relatedView && relatedView.tab !== tab) clearRelatedView();
    const changed = currentView !== (bulk ? "订单批量维护" : tab);
    currentView = bulk ? "订单批量维护" : tab;
    oldSwitchTab(tab);
    $("erpOrderBulkHead").classList.toggle("hidden", !bulk);
    $("panel-表格").classList.toggle("erp-order-bulk-contract", bulk && tab === "合同订单");
    if (bulk) $("erpOrderBulkTable").value = tab;
    const erpViews = ["工作台", "订单中心", "财务驾驶舱", "主数据"];
    for (const view of erpViews) {
      const panel = $("panel-" + view);
      if (panel) panel.classList.toggle("hidden", tab !== view);
    }
    if (erpViews.includes(tab)) $("panel-表格").classList.add("hidden");
    markNav(bulk ? "订单中心" : tab);
    renderLocation();
    if (changed) main.scrollTop = 0;
    if (tab === "工作台") renderDashboard();
    if (tab === "订单中心") renderOrderCenter();
    if (tab === "财务驾驶舱") renderFinance();
    if (tab === "主数据") loadMasterData(false);
    if (workspaceDirty && pendingWorkspace !== workspaceRequest && ["工作台", "订单中心", "财务驾驶舱"].includes(tab)) refreshErpWorkspace();
  };

  window.renderAll = function () {
    oldRenderAll();
    $("erpOrderNew").disabled = !state.data;
    refreshErpWorkspace();
    loadMasterData(false);
  };

  document.querySelectorAll(".erp-nav-item").forEach((button) => {
    button.addEventListener("click", () => navigateView(button.dataset.view));
  });

  $("erpLocation").addEventListener("click", (event) => {
    const button = event.target.closest("[data-return]");
    if (button?.dataset.return === "origin") returnToOrigin();
    if (button?.dataset.return === "archive" && relatedView) {
      const { scroll, tab } = relatedView;
      clearRelatedView();
      window.switchTab("订单中心");
      main.scrollTop = scroll;
      $("erpOrderDetail").querySelector('[data-erp-open="' + tab + '"]')?.focus({ preventScroll: true });
    }
  });

  $("erpOrderNew").addEventListener("click", openNewOrder);
  $("erpOrderEdit").addEventListener("click", () => editSelectedOrder());
  $("erpOrderDelete").addEventListener("click", deleteSelectedOrder);
  $("erpPrevOrder").addEventListener("click", () => stepOrder(-1, false));
  $("erpNextOrder").addEventListener("click", () => stepOrder(1, false));
  $("erpOrderBulk").addEventListener("click", () => window.switchTab("合同订单", true));
  $("erpOrderBulkTable").addEventListener("change", function () { window.switchTab(this.value, true); });
  $("erpOrderBulkBack").addEventListener("click", () => navigateView("订单中心"));
  $("erpOrderSearch").addEventListener("input", renderOrderCenter);
  $("erpOrderStages").addEventListener("click", (event) => {
    const button = event.target.closest("[data-order-stage]");
    if (!button) return;
    orderStage = button.dataset.orderStage;
    renderOrderList();
    $("erpOrderStages").querySelector('[aria-pressed="true"]')?.focus();
  });
  $("erpClearOrderScope").addEventListener("click", () => {
    orderScope = "";
    renderOrderList();
    $("erpOrderSearch").focus();
  });
  $("erpOrderListPage").querySelector("thead").addEventListener("click", (event) => {
    const key = event.target.closest("[data-order-sort]")?.dataset.orderSort;
    if (!key) return;
    orderSort = { key, direction: orderSort.key === key ? -orderSort.direction : 1 };
    renderOrderList();
  });
  $("erpOrderCsv").addEventListener("click", async () => {
    if (!visibleOrders.length) return;
    try {
      const result = await call("export_order_csv", visibleOrders.map((row) => ({
        job: row.job, customer: row.customer, content: row.content, currency: row.currency,
        total_untaxed: row.total_untaxed, stage: row.stage, shipped_count: row.shipped_count,
        device_count: row.device_count, accepted_count: row.accepted_count,
        invoice_pct: row.invoice_pct, paid_pct: row.paid_pct, risk_label: row.risk_label,
        next_action: nextActions.get(row.job)?.title || ""
      })));
      setStatus(result.path, "ok");
      toast("CSV 已导出", "ok");
      await call("open_path", result.path);
    } catch (error) {
      toast(String(error), "error");
    }
  });
  $("erpKpis").addEventListener("click", (event) => {
    const target = event.target.closest("[data-kpi]")?.dataset.kpi;
    if (!target) return;
    if (target === "work") {
      workLane = "";
      renderWorkList();
      $("erpWorkFilters").querySelector("button")?.focus();
      return;
    }
    if (target === "finance") {
      selectedFinanceBucket = "";
      $("erpFinanceFilter").value = "";
      navigateView("财务驾驶舱");
      return;
    }
    orderScope = orderScopes[target] ? target : "";
    orderStage = "";
    $("erpOrderSearch").value = "";
    navigateView("订单中心");
  });
  $("erpWorkFilters").addEventListener("click", (event) => {
    const button = event.target.closest("[data-work-lane]");
    if (!button) return;
    workLane = button.dataset.workLane;
    renderWorkList();
    $("erpWorkFilters").querySelector('[aria-pressed="true"]')?.focus();
  });

  $("erpAddWorkItem").addEventListener("click", function () { openWorkItem(""); });
  $("workItemClose").addEventListener("click", closeWorkItem);
  $("workItemCancel").addEventListener("click", closeWorkItem);
  $("workItemSave").addEventListener("click", saveWorkItem);
  $("erpWorkList").addEventListener("click", async function (event) {
    const complete = event.target.closest("[data-work-complete]");
    const postpone = event.target.closest("[data-work-postpone]");
    if (!complete && !postpone) {
      openFromRows(event, "erpWorkList");
      return;
    }
    try {
      let result;
      if (complete) {
        result = await call("complete_work_item", complete.dataset.workComplete);
        toast("待办已完成", "ok");
      } else {
        const action = (erpWorkspace?.actions || []).find(function (x) {
          return x.manual && x.source_id === postpone.dataset.workPostpone;
        });
        if (!action?.work_item) return;
        const base = action.due_date ? new Date(action.due_date + "T00:00:00") : new Date();
        base.setDate(base.getDate() + 1);
        const suggested = [base.getFullYear(), String(base.getMonth() + 1).padStart(2, "0"),
          String(base.getDate()).padStart(2, "0")].join("-");
        const due = prompt(tr("新的截止日（YYYY-MM-DD）"), suggested);
        if (due === null || !due.trim()) return;
        result = await call("save_work_item", { ...action.work_item, due_date: due.trim(), status: "open" });
        toast("待办已延期", "ok");
      }
      applyBackendState({ revision: result.revision });
      await refreshErpWorkspace();
    } catch (error) {
      toast(String(error), "error");
    }
  });

  ["erpAging", "erpForecast"].forEach(function (id) {
    $(id).addEventListener("click", function (event) {
      const row = event.target.closest("[data-finance-bucket]");
      if (!row) return;
      const key = row.dataset.financeKind + "::" + row.dataset.financeBucket;
      selectedFinanceBucket = selectedFinanceBucket === key ? "" : key;
      const index = Array.from($(id).children).indexOf(row);
      renderFinance();
      $(id).children[index]?.focus({preventScroll:true});
      $("erpFinanceRows").scrollTop = 0;
    });
  });
  $("erpFinanceClear").addEventListener("click", () => {
    selectedFinanceBucket = "";
    $("erpFinanceFilter").value = "";
    renderFinance();
    $("erpFinanceFilter").focus();
  });
  $("erpFinanceScope").addEventListener("click", event => {
    if (event.target.id === "erpUnknown") {
      selectedFinanceBucket = "aging::待确认";
      $("erpFinanceFilter").value = "金额待定";
      renderFinance();
    } else if (event.target.id !== "erpJump") return;
    $("erpFinanceRows").scrollTop = 0;
    $("erpFinanceRows").closest("section").scrollIntoView({block: "start"});
    $("erpFinanceRows").focus({preventScroll: true});
  });
  $("erpFinanceFilter").addEventListener("input", renderFinance);
  $("erpFinanceRows").addEventListener("click", event => {
    openFromRows(event, "erpFinanceRows", event.target.closest("[data-terms]") ? "付款条件" : "应收");
  });

  $("erpAddCustomer").addEventListener("click", function () { saveMaster("customer", {}); });
  $("erpAddContact").addEventListener("click", function () { saveMaster("contact", {}); });
  $("erpAddModel").addEventListener("click", function () { saveMaster("model", {}); });
  $("erpAddPaymentTemplate").addEventListener("click", function () { saveMaster("payment_template", {}); });
  ["erpCustomerMaster", "erpContactMaster", "erpModelMaster", "erpPaymentMaster"].forEach(function (id) {
    $(id).addEventListener("click", function (event) {
      const row = event.target.closest("[data-master-kind]");
      if (!row || !erpMasterData) return;
      const kind = row.dataset.masterKind;
      const pools = {
        customer: erpMasterData.customers || [],
        contact: erpMasterData.contacts || [],
        model: erpMasterData.models || [],
        payment_template: erpMasterData.payment_templates || []
      };
      const idField = kind === "customer" ? "customer_id" : kind === "contact" ? "contact_id" : kind === "model" ? "model_id" : "template_id";
      const record = (pools[kind] || []).find(function (x) { return String(x[idField]) === row.dataset.masterId; }) || {};
      saveMaster(kind, record);
    });
  });

  function openFromRows(event, id, fallbackTab = "总览") {
    const node = event.target.closest("[data-job]");
    if (!node) return;
    const jobs = Array.from($(id).querySelectorAll("button[data-job]"), (button) => button.dataset.job);
    openOrder(node.dataset.job, node.dataset.archiveTab || fallbackTab, jobs, id);
  }

  $("erpOrderRows").addEventListener("click", (event) => openFromRows(event, "erpOrderRows"));
  $("erpActivityList").addEventListener("click", (event) => openFromRows(event, "erpActivityList"));
  $("erpOrderDetail").addEventListener("change", event => {
    if (event.target.id !== "erpAcceptanceFilter") return;
    acceptanceFilter = event.target.value;
    renderOrderDetail(selectedJob);
    $("erpAcceptanceFilter")?.focus({ preventScroll: true });
  });
  $("erpOrderDetail").addEventListener("click", (event) => {
    if (handleTail(event)) return;
    const tab = event.target.closest("[data-detail-tab]");
    if (tab) {
      selectedDetailTab = tab.dataset.detailTab;
      const group = tab.closest(".erp-lifecycle") ? ".erp-lifecycle" : ".erp-detail-tabs";
      renderOrderDetail(selectedJob);
      const nextFocus = $("erpOrderDetail").querySelector(group + ' [aria-pressed="true"]');
      (nextFocus || $("erpOrderDetail").querySelector("h2"))?.focus();
      return;
    }
    const addWork = event.target.closest("[data-add-work]");
    if (addWork) { openWorkItem(addWork.dataset.addWork); return; }
    const edit = event.target.closest("[data-order-edit]");
    if (edit) { editSelectedOrder(edit.dataset.orderEdit); return; }
    const button = event.target.closest("[data-erp-open]");
    if (button) openRelated(button.dataset.erpOpen);
  });

  const searchInput = $("erpGlobalSearch");
  const searchBox = $("erpSearchResults");
  $("erpSearchShortcut").textContent = /Mac/.test(navigator.platform) ? "⌘K" : "Ctrl K";

  function closeSearch() {
    searchBox.classList.add("hidden");
    searchInput.setAttribute("aria-expanded", "false");
    searchInput.removeAttribute("aria-activedescendant");
    searchSelection = -1;
  }

  function selectSearchItem(index) {
    const options = Array.from(searchBox.querySelectorAll('[role="option"]:not([hidden])'));
    if (!options.length) return;
    searchSelection = (index + options.length) % options.length;
    options.forEach((item, i) => item.setAttribute("aria-selected", i === searchSelection));
    searchInput.setAttribute("aria-activedescendant", options[searchSelection].id);
    options[searchSelection].scrollIntoView({ block: "nearest" });
  }

  function paintSearch(expanded = false) {
    const query = searchInput.value.trim();
    if (!query) { closeSearch(); return; }
    const rows = globalMatches(query);
    const shown = expanded === true ? rows : rows.slice(0, 12);
    searchBox.innerHTML = shown.length ? shown.map(({ job, tab, order, label }, i) =>
      '<div id="erpResult' + i + '" class="erp-search-item" role="option" data-job="' + esc(job) + '" data-archive-tab="' +
      esc(tab) + '"><span class="erp-search-kind">' + (tab === "总览" ? "订单" : tab) + '</span><span><b>' + esc(job) + '</b> · ' +
      esc(order.customer) + '<small>' + esc(label || order.stage) + '</small></span></div>').join("") :
      '<div class="erp-search-item">没有匹配结果</div>';
    if (shown.length < rows.length) {
      searchBox.insertAdjacentHTML("beforeend", '<div id="erpSearchMore" class="erp-search-more" role="option" data-more>' +
        '<span>已显示 ' + shown.length + ' / ' + rows.length + ' 项</span><b>查看全部匹配 →</b></div>');
    }
    if (expanded === true) {
      const filters = ["", ...new Set(rows.map(row => row.tab))];
      searchBox.insertAdjacentHTML("afterbegin", '<div class="erp-search-tabs">' +
        filters.map(tab => '<button type="button" data-search-tab="' + esc(tab) + '" aria-pressed="' +
          (!tab) + '">' + esc(tab === "总览" ? "订单" : tab || "全部") + '</button>').join("") + '</div>');
    }
    searchBox.scrollTop = 0;
    searchBox.classList.remove("hidden");
    searchInput.setAttribute("aria-expanded", "true");
    searchInput.removeAttribute("aria-activedescendant");
    searchSelection = -1;
  }

  function openSearchResult(node) {
    if (!node) return;
    if (node.hasAttribute("data-more")) {
      paintSearch(true);
      selectSearchItem(12);
      return;
    }
    const jobs = Array.from(searchBox.querySelectorAll("[data-job]:not([hidden])"), (item) => item.dataset.job);
    closeSearch();
    searchInput.value = "";
    openOrder(node.dataset.job, node.dataset.archiveTab, jobs);
  }

  searchInput.addEventListener("input", paintSearch);
  searchInput.addEventListener("focus", paintSearch);
  searchInput.addEventListener("keydown", (event) => {
    if (event.isComposing) return;
    if (event.key === "Tab") { closeSearch(); return; }
    if (event.key === "Escape") { closeSearch(); return; }
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      if (searchBox.classList.contains("hidden")) paintSearch();
      selectSearchItem(event.key === "ArrowDown" ? searchSelection + 1 : (searchSelection < 0 ? -1 : searchSelection - 1));
    }
    if (event.key === "Enter" && !searchBox.classList.contains("hidden")) {
      event.preventDefault();
      openSearchResult(searchBox.querySelectorAll('[role="option"]:not([hidden])')[Math.max(0, searchSelection)]);
    }
  });
  searchBox.addEventListener("mousedown", (event) => event.preventDefault());
  searchBox.addEventListener("click", event => {
    const filter = event.target.closest("[data-search-tab]");
    if (!filter) return openSearchResult(event.target.closest('[role="option"]'));
    const tab = filter.dataset.searchTab;
    for (const item of searchBox.querySelectorAll("[data-job]")) {
      item.hidden = !!tab && item.dataset.archiveTab !== tab;
    }
    for (const button of searchBox.querySelectorAll("[data-search-tab]")) {
      button.setAttribute("aria-pressed", button === filter);
    }
    selectSearchItem(0);
    searchBox.scrollTop = 0;
  });
  document.addEventListener("mousedown", (event) => {
    if (!event.target.closest(".erp-global-search")) closeSearch();
  });

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !$("workItemModal").classList.contains("hidden")) {
      closeWorkItem();
      return;
    }
    if (event.isComposing || event.defaultPrevented || document.querySelector("dialog[open], .modal:not(.hidden), .modal-backdrop:not(.hidden)")) return;
    if ((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === "k") {
      event.preventDefault();
      searchInput.focus();
      searchInput.select();
      paintSearch();
      return;
    }
    if (event.metaKey || event.ctrlKey || event.altKey) return;
    const filter = currentView === "订单中心" && !selectedJob ? $("erpOrderSearch") :
      currentView === "财务驾驶舱" ? $("erpFinanceFilter") : currentView === "报价单" ? $("quoteSearch") :
      !$("panel-表格").classList.contains("hidden") ? $("filterKeyword") : null;
    if (event.key === "Escape" && filter && filter === document.activeElement && filter.value) {
      filter.value = "";
      filter.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }
    if (event.target.closest?.("input, textarea, select, [contenteditable]")) return;
    if (event.key === "/" && filter) {
      event.preventDefault();
      filter.focus();
    }
    if (currentView === "订单中心" && selectedJob && ["[", "]"].includes(event.key)) {
      event.preventDefault();
      stepOrder(event.key === "[" ? -1 : 1);
    }
  });

})();
