import pathlib
import shutil
import subprocess
import unittest


class FrontendSaveTests(unittest.TestCase):
    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_calendar_closes_before_notifying_form_even_on_same_date(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        dismiss = source[source.index("function closeDatePicker("):source.index("function positionDateCalendar(")]
        select = source[source.index('dateCalendar.addEventListener("click"'):
                        source.index('dateCalendar.addEventListener("keydown"')]
        script = r'''
const assert = require("node:assert/strict");
let click, activeDatePicker;
const dateCalendar = {
  hidden: false,
  addEventListener(name, handler) { click = handler; },
};
''' + dismiss + select + r'''
const button = {
  isConnected: true,
  setAttribute(name, value) { this[name] = value; },
  focus() {},
};
const events = [];
const native = {
  value: "2026-12-10",
  dispatchEvent(event) {
    assert.equal(dateCalendar.hidden, true);
    events.push(event.type);
  },
};
const day = {dataset: {date: "2026-12-12"}};
for (const expected of [["input", "change"], []]) {
  activeDatePicker = {button, native};
  dateCalendar.hidden = false;
  click({target: {closest: () => day}});
  assert.equal(native.value, "2026-12-12");
  assert.equal(dateCalendar.hidden, true);
  assert.equal(button["aria-expanded"], "false");
  assert.deepEqual(events.splice(0), expected);
}
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_custom_quotation_warranty_survives_option_refresh(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        render = source[source.index("function renderQuoteOptions("):source.index("function renderQuotePaymentPresets(")]
        load = source[source.index("async function loadQuoteOptions("):source.index("// Legacy endpoint kept for old databases/releases:")]
        script = r'''
const assert = require("node:assert/strict");
const s = value => String(value ?? "");
const esc = value => s(value).replaceAll("&", "&amp;").replaceAll('"', "&quot;").replaceAll("<", "&lt;");
const custom = "2 years warranty after final acceptance";
const options = {issuer_presets:[], default_warranty:"默认质保",
  warranty_options:["默认质保", "历史质保", "历史质保"], incoterm_options:["CIP"]};
const state = {quoteOptions:options, currentQuotation:{warranty:"已保存的旧条款"}};
const elements = {quoteIssuerKey:{tagName:"SELECT", value:"beijing"},
  quoteWarranty:{tagName:"INPUT", value:custom}, dlQuoteWarranty:{innerHTML:""},
  quoteIncoterm:{tagName:"SELECT", value:"CIP", innerHTML:""}};
const $ = id => elements[id];
const quoteSelectValue = (element, value) => {
  assert.equal(element.tagName, "SELECT"); element.value = value;
};
const applyIssuerPreset = () => {}, renderQuotePaymentPresets = () => {};
const call = async () => options;
const toast = error => {throw new Error(error);};
''' + render + load + r'''
(async () => {
  renderQuoteOptions(options, {warranty:custom, incoterm:"CIP"});
  assert.equal(elements.quoteWarranty.value, custom);
  assert.ok(elements.dlQuoteWarranty.innerHTML.includes(custom));
  assert.ok(elements.dlQuoteWarranty.innerHTML.includes("默认质保"));
  assert.equal(elements.dlQuoteWarranty.innerHTML.match(/历史质保/g).length, 2);
  elements.quoteWarranty.value = '到货后24个月 & "延长"';
  await loadQuoteOptions("客户", "en");
  assert.equal(elements.quoteWarranty.value, '到货后24个月 & "延长"');
  assert.ok(elements.dlQuoteWarranty.innerHTML.includes("&amp; &quot;延长&quot;"));
  elements.quoteWarranty.value = "";
  await loadQuoteOptions("客户", "zh");
  assert.equal(elements.quoteWarranty.value, "");
})().catch(error => {console.error(error); process.exitCode = 1;});
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_operational_table_default_sort_is_descending_and_keeps_empty_dates_last(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        functions = source[source.index("const DEFAULT_TABLE_SORT"):source.index("function visibleRows(")]
        script = r'''
const assert = require("node:assert/strict");
const s = value => String(value ?? "");
const window = {};
''' + functions + r'''
const invoices = sortTableRows("开票记录", [
  {"记录ID":"old", "开票日":"2026-08-01", "JOB No":"26BS001"},
  {"记录ID":"empty", "开票日":"", "JOB No":"26BS099"},
  {"记录ID":"new", "开票日":"2026-09-01", "JOB No":"25BS001"},
]);
assert.deepEqual(invoices.map(row => row["记录ID"]), ["new", "old", "empty"]);
const devices = sortTableRows("设备台账", [
  {"记录ID":"older-device", "JOB No":"26BS001", "签收日":"2026-08-01"},
  {"记录ID":"newer-device", "JOB No":"26BS001", "签收日":"2026-09-01"},
  {"记录ID":"new-job", "JOB No":"26BS002", "签收日":""},
]);
assert.deepEqual(devices.map(row => row["记录ID"]), ["new-job", "newer-device", "older-device"]);
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_new_order_payment_preset_applies_selected_history_terms(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        function = source[source.index("function applyNocPaymentPreset("):source.index("function applyNocCustomerMasterDefaults(")]
        script = r'''
const assert = require("node:assert/strict");
const state = {_nocPaymentOptions:[{items:[
  {kind:"预付款", ratio:30, days:0, trigger:"合同生效后", description_zh:"预付款条款"},
  {kind:"发货款", ratio:70, days:30, trigger:"货到签收后", description_zh:"发货款条款"},
]}]};
const elements = {nocTermRows:{innerHTML:""}, nocMasterTermTemplate:{value:"template-1"}};
const $ = id => elements[id];
const rows = [];
const addNocTermRow = (...values) => rows.push(values);
let refreshed = false;
const nocTermSummary = () => {refreshed = true;};
''' + function + r'''
applyNocPaymentPreset("0");
assert.equal(elements.nocMasterTermTemplate.value, "");
assert.equal(rows.length, 2);
assert.deepEqual(rows[0], ["预付款", 30, 0, "合同生效后", "预付款条款"]);
assert.deepEqual(rows[1], ["发货款", 70, 30, "货到签收后", "发货款条款"]);
assert.equal(refreshed, true);
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_revision_only_save_refreshes_footer_without_replacing_data(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        function = source[source.index("function applyBackendState(r)"):source.index("function saveSnapshot()")]
        script = r'''
const assert = require("node:assert/strict");
const data = {draft:"keep"};
const state = {data, schema:{}, databaseInfo:{revision:14}};
let displayedRevision;
const renderCounts = () => {displayedRevision = state.databaseInfo.revision;};
const recomputeDerived = () => {throw new Error("metadata update must not recompute drafts");};
''' + function + r'''
applyBackendState({revision:15});
assert.equal(displayedRevision,15);
assert.equal(state.data,data);
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_unpaid_query_preserves_unknown_totals_and_exact_known_cents(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        function = source[source.index("function queryRows(table)"):source.index("async function refreshUnpaidRows()")]
        script = r'''
const assert = require("node:assert/strict");
const s = value => String(value ?? "");
const _unpaidRows = [
  {"JOB No":"A", "客户":"GTX", "未回收金额":null},
  {"JOB No":"A", "客户":"GTX", "未回收金额":0.1},
  {"JOB No":"A", "客户":"GTX", "未回收金额":0.2},
  {"JOB No":"B", "客户":"GTX", "未回收金额":0},
];
''' + function + r'''
const rows = queryRows("未付款订单");
assert.equal(rows[0]["未回收合计"], null);
assert.equal(rows[0]["已知未回收合计"], 0.3);
assert.equal(rows[0]["金额待确认项数"], 1);
assert.equal(rows[1]["未回收合计"], 0);
assert.equal(rows[1]["金额待确认项数"], 0);
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_workspace_ignores_old_response_after_edit(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/erp_v2.js").read_text(encoding="utf-8")
        functions = source[source.index("  async function refreshErpWorkspace()"):source.index("  function progress(")]
        script = r'''
const assert = require("node:assert/strict");
const state = {data: {value: "first"}, rules: {}, tab: "工作台"};
let workspaceRequest = 0, workspaceDirty = true, workspaceTimer = null, erpWorkspace = null;
const window = {}, document = {body: {}}, $ = () => null;
const clearTimeout = () => {}, setTimeout = () => 1, toast = () => {};
let renders = 0;
const renderDashboard = () => {renders++;}, renderOrderCenter = () => {}, renderFinance = () => {};
const pending = [], submitted = [];
const call = async (name, data) => {submitted.push(data); return await new Promise(resolve => pending.push(resolve));};
'''
        script += functions + r'''
(async () => {
  const first = refreshErpWorkspace();
  state.data.value = "second";
  window.invalidateErpWorkspace();
  const second = refreshErpWorkspace();
  assert.equal(submitted[0].value, "first");
  pending[1]({version: "new"}); await second;
  pending[0]({version: "old"}); await first;
  assert.equal(erpWorkspace.version, "new");
  assert.equal(renders, 1);
  assert.equal(workspaceDirty, false);
})().catch(error => {console.error(error); process.exitCode = 1;});
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_finance_filter_recalculates_totals_and_buckets(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/erp_v2.js").read_text(encoding="utf-8")
        function = source[source.index("  function filteredFinance("):source.index("  function financeRowsForView(")]
        script = 'const assert = require("node:assert/strict"); const s = value => String(value || "");\n' + function + r'''
const rows = [{job: "A", customer: "GTX", amount: 0.1, currency: "RMB"},
              {job: "B", customer: "GTX", amount: 0.2, currency: "RMB"},
              {job: "C", customer: "Other", amount: 10, currency: "RMB"},
              {job: "D", customer: "GTX", amount: null, currency: "RMB"}];
const finance = {rows, aging: [{bucket: "待确认", rows}], forecast: [{bucket: "已逾期", rows}]};
const result = filteredFinance(finance, "gtx");
assert.equal(result.rows.length, 3);
assert.equal(result.open_amounts.RMB, 0.3);
assert.equal(result.overdue_amounts.RMB, 0.3);
assert.equal(result.aging[0].count, 3);
assert.equal(result.aging[0].amounts.RMB, 0.3);
assert.equal(finance.rows.length, 4);
assert.equal(filteredFinance(finance, "missing").rows.length, 0);
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js is required")
    def test_edit_while_saving_is_retained(self):
        source = (pathlib.Path(__file__).resolve().parents[1] / "ui/app.js").read_text(encoding="utf-8")
        functions = source[source.index("function applyBackendState(r)"):source.index('$("btnSave").addEventListener')]
        script = r'''
const assert = require("node:assert/strict");
const state = {data: {value: "first"}, rules: {}, dirty: true};
let finish, submitted;
const call = async (name, data) => {submitted = data; return await new Promise(resolve => finish = resolve);};
const pendingAuditContext = () => ({});
let cleared = false;
const clearPendingAuditActions = () => {cleared = true;};
const setStatus = () => {}, toast = () => {}, renderAll = () => {};
const switchTab = () => {}, renderSummary = () => {}, recomputeDerived = () => {};
'''
        script += functions + r'''
(async () => {
  const saving = saveCurrent(true);
  state.data.value = "second";
  assert.equal(submitted.value, "first", "request must own a snapshot");
  finish({data: {value: "first"}, revision: 2});
  await saving;
  assert.equal(state.data.value, "second");
  assert.equal(state.dirty, true);
  assert.equal(cleared, false);
  assert.equal(state.databaseInfo.revision, 2);
})().catch(error => {console.error(error); process.exitCode = 1;});
'''
        result = subprocess.run(["node", "-e", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)
