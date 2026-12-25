"""Behavioral coverage for order and payment-term maintenance in the order center."""
import json
import pathlib
import re
import shutil
import subprocess
import unittest

import core
from tests.test_database import sample_data


ROOT = pathlib.Path(__file__).resolve().parents[1]


@unittest.skipUnless(shutil.which("node"), "Node.js is required")
class OrderCenterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = (ROOT / "ui/app.js").read_text(encoding="utf-8")
        cls.erp = (ROOT / "ui/erp_v2.js").read_text(encoding="utf-8")
        cls.html = (ROOT / "ui/index.html").read_text(encoding="utf-8")
        cls.schema = {
            table: [[field[0], field[1], field[2] if len(field) > 2 else [],
                     field[0] in core.DERIVED.get(table, [])] for field in fields]
            for table, fields in core.SCHEMA.items()
        }

    def functions(self, *names):
        chunks = []
        for name in names:
            match = re.search(r"^(?:async )?function " + name + r"\(", self.app, re.M)
            self.assertIsNotNone(match, name)
            end = self.app.index("\n}", match.start()) + 2
            chunks.append(self.app[match.start():end])
        return "\n".join(chunks)

    def run_js(self, script):
        result = subprocess.run(
            ["node"],
            input='const assert = require("node:assert/strict");\n' + script,
            cwd=ROOT, capture_output=True, text=True, encoding="utf-8",
        )
        self.assertEqual(result.returncode, 0, result.stderr)

    def harness(self):
        return "const state = " + json.dumps({
            "schema": self.schema, "data": sample_data(), "tab": "订单中心",
        }, ensure_ascii=False) + r''';
state.selection = new Set(); state.auditActions = new Set();
state.jobFilter = new Set(["26BS001"]); state.dirty = false;
const nodes = new Map();
function closeDatePicker() {}
function $(id) {
  if (id === "erpQuickNew") return null;
  if (!nodes.has(id)) {
    const classes = new Set(["hidden"]);
    nodes.set(id, {value:"", innerHTML:"", textContent:"", disabled:false, dataset:{}, scrollTop:0,
      setAttribute(){}, querySelector(){return $(id + "-child");}, querySelectorAll(){return [];}, focus(){},
      listeners:{}, classList:{add(c){classes.add(c);}, remove(c){classes.delete(c);},
        toggle(c, force){if (force ?? !classes.has(c)) classes.add(c); else classes.delete(c);},
        contains(c){return classes.has(c);}},
      addEventListener(event, callback){this.listeners[event] = callback;}});
  }
  return nodes.get(id);
}
let inputs = [], termRows = [], errors = [], focused, deleted, editCall, notice;
const document = {getElementById:$, addEventListener(){}, querySelector(selector){return selector === "main" ? $("main") : null;},
  querySelectorAll(selector) {
    if (selector.startsWith("#entryBody [data-contract-field]")) return inputs;
    if (selector === "#entryTermRows tr") return termRows;
    return [];
  }};
const window = {switchTab(tab){state.tab = tab;}, renderAll(){}, addEventListener(){},
  focusErpOrder(...args){focused = args;}, invalidateErpWorkspace(){}};
const toast = (...args) => {notice = args;};
const renderGrid = () => {}, renderCounts = () => {}, renderSummary = () => {};
const recomputeDerived = () => {};
const showEntryErrors = value => {errors = value;};
const currentContext = () => ({job:"26BS001"});
const buildNocDatalists = () => {}, selectedRowIndexes = () => [];
const renderEntryBody = () => {};
let nextId = 0;
const newLocalId = () => "local-" + (++nextId);
const ENTRY_TITLES = {"合同订单":"编辑订单", "付款条件":"录入付款条件"};
const GRID_WRAP_FIELDS = new Set(["订单内容", "设备型号", "付款条件", "说明", "备注"]);
function fillContract(values) {
  inputs = fieldsOf("合同订单").filter(f => !f.derived).map(f => ({
    dataset:{contractField:f.name}, value:String(values[f.name] ?? "")
  }));
}
function fillTerms(rows) {
  termRows = rows.map(row => ({dataset:{rid:row.rid || ""}, querySelector(selector) {
    return {value:row[{".et-kind":"kind", ".et-ratio":"ratio", ".et-days":"days",
      ".et-trigger":"trigger", ".et-desc":"desc"}[selector]] ?? ""};
  }}));
}
''' + self.functions("s", "esc", "fieldsOf", "val", "parseDateInput", "updateRec",
                      "markAuditAction", "openEntryModal", "closeEntryModal",
                      "renderContractEntry", "jobNoError", "commitContractEntry", "finishEntryCommit",
                      "customerForJob", "entryJobOptions", "entryJobSection",
                      "readEntryTerms", "commitPaymentTermsEntry", "tryCascadeDelete")

    def erp_harness(self):
        # Expose the IIFE's private navigation to the test VM.
        source = self.erp.replace("\n})();", """
  window.testCenter = {renderOrderCenter, selectedOrder, editSelectedOrder, deleteSelectedOrder,
    openOrder, returnToOrigin, stepOrder,
    setWorkspace(value) { erpWorkspace = value; workspaceDirty = false; },
    getJob() { return selectedJob; }};
})();""")
        return self.harness() + self.functions("switchTab") + r'''
const ENTRY_ACTION_LABELS = {"合同订单":"＋ 新建订单", "付款条件":"＋ 录入付款条件", "设备台账":"＋ 录入/修改设备"};
const closeColFilter = () => {}, updateMoveInButton = () => {};
window.switchTab = switchTab;
const openNewOrder = () => {};
const isBlankTransaction = () => false;
const openEntryModalOriginal = openEntryModal;
openEntryModal = (...args) => {editCall = args;};
const tryCascadeDeleteOriginal = tryCascadeDelete;
tryCascadeDelete = indexes => {deleted = indexes; return false;};
''' + source + r'''
const center = window.testCenter;
const other = {"记录ID":"contract-2", "JOB No":"26DS002", "客户":"另一个客户"};
state.data["合同订单"].push(other);
center.setWorkspace({orders:state.data["合同订单"].map(row => ({
  job:row["JOB No"], customer:row["客户"], content:"", stage:"受注", device_count:1,
  total_untaxed:100, currency:"RMB", stage_index:0, shipped_count:0, accepted_count:0,
  invoice_pct:0, paid_pct:0, risk_label:"-", risk_level:"low"
}))});
window.switchTab("订单中心");
'''

    def test_single_create_entry_and_no_legacy_order_or_terms_navigation(self):
        self.assertNotIn('id="erpQuickNew"', self.html)
        self.assertNotIn('$("erpQuickNew")', self.erp)
        self.assertEqual(self.html.count('id="erpOrderNew"'), 1)
        for table in ("合同订单", "付款条件"):
            self.assertNotIn(f'data-view="{table}"', self.html)
            self.assertNotIn(f'data-tab="{table}"', self.html)
            self.assertNotIn(f'data-erp-open="{table}"', self.erp)
        # Executing the real script also detects stale bindings to removed DOM nodes.
        self.run_js(self.erp_harness() + r'''
assert.equal(typeof $("erpOrderEdit").listeners.click, "function");
assert.equal(typeof $("erpOrderDelete").listeners.click, "function");
center.openOrder("26BS001");
window.switchTab("付款条件");
assert.equal(state.tab, "订单中心");
assert.ok($("erpOrderDetail").innerHTML.includes('data-order-edit="付款条件"'));
window.switchTab("合同订单");
assert.equal(state.tab, "订单中心");
''')

    def test_bulk_view_reuses_grid_preserves_language_refresh_and_leaves_other_pages_intact(self):
        self.run_js(self.erp_harness() + r'''
const grid = $("panel-表格");
state.selection = new Set(["contract-1"]);
$("erpOrderBulk").listeners.click();
assert.equal(state.tab, "合同订单");
assert.equal($("erpOrderBulkTable").value, "合同订单");
assert.equal($("erpOrderBulkHead").classList.contains("hidden"), false);
assert.equal($("panel-订单中心").classList.contains("hidden"), true);
assert.equal(grid.classList.contains("hidden"), false);
assert.equal(grid.classList.contains("erp-order-bulk-contract"), true);
assert.equal(state.selection.size, 0, "entering the table clears unrelated selections");
window.switchTab(state.tab);  // Language changes re-enter the current route.
assert.equal(state.tab, "合同订单");
assert.equal($("erpOrderBulkHead").classList.contains("hidden"), false);
$("erpOrderBulkTable").value = "付款条件";
$("erpOrderBulkTable").listeners.change.call($("erpOrderBulkTable"));
assert.equal(state.tab, "付款条件");
assert.equal(grid.classList.contains("erp-order-bulk-contract"), false);
assert.equal($("btnAddRecord").textContent, "＋ 录入付款条件");
$("erpOrderBulkBack").listeners.click();
assert.equal(state.tab, "订单中心");
assert.equal($("erpOrderBulkHead").classList.contains("hidden"), true);
assert.equal(grid.classList.contains("hidden"), true);
assert.equal($("panel-订单中心").classList.contains("hidden"), false);
$("erpOrderBulk").listeners.click();
window.switchTab("设备台账");
assert.equal(state.tab, "设备台账");
assert.equal($("panel-表格"), grid, "all business pages keep the original grid and bindings");
assert.equal(grid.classList.contains("hidden"), false);
assert.equal(grid.classList.contains("erp-order-bulk-contract"), false);
assert.equal($("erpOrderBulkHead").classList.contains("hidden"), true);
assert.equal($("btnAddRecord").textContent, "＋ 录入/修改设备");
''')

    def test_archive_actions_follow_open_order_and_return_preserves_filters(self):
        self.run_js(self.erp_harness() + r'''
center.openOrder("26DS002", "总览", ["26DS002", "26BS001"]);
$("erpOrderEdit").listeners.click();
assert.deepEqual(editCall, ["合同订单", {job:"26DS002", returnToOrder:true}]);
$("erpOrderDelete").listeners.click();
assert.deepEqual(deleted, [1]);
center.stepOrder(1);
assert.equal(center.getJob(), "26BS001");
center.deleteSelectedOrder();
assert.deepEqual(deleted, [0], "only the order shown in the archive may be deleted");
$("erpOrderSearch").value = "原客户";
center.returnToOrigin();
assert.equal($("erpOrderSearch").value, "原客户");
assert.equal(center.getJob(), "");
assert.equal($("erpOrderListPage").classList.contains("hidden"), false);
$("erpOrderSearch").value = "does-not-exist";
center.renderOrderCenter();
assert.ok($("erpOrderRows").innerHTML.includes("没有匹配订单"));
assert.equal($("erpOrderEdit").disabled, true);
assert.equal($("erpOrderDelete").disabled, true);
editCall = deleted = undefined;
center.editSelectedOrder(); center.deleteSelectedOrder();
assert.equal(editCall, undefined); assert.equal(deleted, undefined);
''')

    def test_payment_edit_uses_highlight_and_locks_job_instead_of_stale_grid_filter(self):
        self.run_js(self.erp_harness() + r'''
center.openOrder("26DS002", "总览", ["26DS002", "26BS001"]);
$("erpOrderDetail").listeners.click({target:{closest(selector) {
  return selector === "[data-order-edit]" ? {dataset:{orderEdit:"付款条件"}} : null;
}}});
assert.deepEqual(editCall, ["付款条件", {job:"26DS002", returnToOrder:true}]);
assert.deepEqual([...state.jobFilter], ["26BS001"]);
openEntryModalOriginal(...editCall);
assert.equal(state._entry.job, "26DS002");
assert.ok(entryJobSection(state._entry.job).includes('id="entryJob" disabled'));
''')

    def test_header_editor_covers_canonical_fields_and_cancel_is_atomic(self):
        self.run_js(self.harness() + r'''
const before = JSON.stringify(state.data);
openEntryModal("合同订单", {job:"26BS001", returnToOrder:true});
const html = renderContractEntry();
for (const field of fieldsOf("合同订单")) {
  assert.ok(html.includes('data-contract-field="' + field.name + '"'), field.name);
  assert.equal(html.includes('data-contract-field="' + field.name + '" readonly'), field.derived);
}
assert.ok(html.includes('type="date"'));
closeEntryModal();
assert.equal(JSON.stringify(state.data), before);
assert.equal(state.dirty, false);
''')

    def test_header_validation_rejects_duplicate_job_missing_customer_and_invalid_date_atomically(self):
        self.run_js(self.harness() + r'''
state.data["合同订单"].push({"记录ID":"other", "JOB No":"26BS002", "客户":"其他客户"});
const before = JSON.stringify(state.data);
openEntryModal("合同订单", {job:"26BS001", returnToOrder:true});
for (const values of [
  {"JOB No":"26BS002", "客户":"客户"},
  {"JOB No":"   ", "客户":"客户"},
  {"JOB No":"26BS003", "客户":""},
  {"JOB No":"26BS003", "客户":"客户", "合同生效日":"20260230"}
]) {
  errors = [];
  fillContract({...state.data["合同订单"][0], ...values});
  commitContractEntry();
  assert.ok(errors.length, JSON.stringify(values));
  assert.equal(JSON.stringify(state.data), before);
  assert.equal(state.dirty, false);
}
''')

    def test_header_rename_keeps_identity_metadata_and_updates_all_children(self):
        self.run_js(self.harness() + r'''
const record = state.data["合同订单"][0];
record["设备型号"] = "自动型号"; record["总台数"] = 1;
openEntryModal("合同订单", {job:"26BS001", returnToOrder:true});
fillContract({...record, "JOB No":"mix-00X/9.1#A", "客户":"新客户", "担当者":"新担当者",
  "订单内容":"新内容", "发货方式":"陆运", "发货地点":"上海", "送货地点":"合肥",
  "币种":"JPY", "来源报价ID":"quote-existing", "来源报价单号":"Q-001",
  "合同生效日":"20261105", "备注":"新备注"});
// Reordering after opening must not change the target identified by record ID.
state.data["合同订单"].unshift({"记录ID":"other", "JOB No":"26BS002", "客户":"其他客户"});
commitContractEntry();
assert.deepEqual(errors, []);
assert.equal(record["JOB No"], "mix-00X/9.1#A");
assert.equal(record["记录ID"], "contract-1");
assert.deepEqual(record["关联合同"], ["remote-link"]);
assert.equal(record["合同生效日"], "2026-11-05");
assert.equal(record["来源报价ID"], "quote-existing");
assert.equal(record["备注"], "新备注");
assert.equal(record["设备型号"], "自动型号");
assert.equal(record["总台数"], 1);
assert.equal(state.data["合同订单"][0]["客户"], "其他客户");
for (const table of Object.keys(state.schema).filter(t => t !== "合同订单")) {
  assert.ok(state.data[table].every(row => row["JOB No"] === "mix-00X/9.1#A"), table);
}
assert.deepEqual([...state.jobFilter], ["mix-00X/9.1#A"]);
assert.deepEqual(focused, ["mix-00X/9.1#A", "总览"]);
assert.equal(state.tab, "订单中心");
assert.ok(state.auditActions.has("edit_order"));
assert.equal(state.dirty, true);
''')

    def test_cascade_delete_cancels_at_either_confirmation_and_only_deletes_target(self):
        self.run_js(self.harness() + r'''
for (const table of Object.keys(state.schema)) {
  state.data[table].push({"记录ID":"other-" + table, "JOB No":"26DS002"});
}
const before = JSON.stringify(state.data);
let answers;
globalThis.confirm = () => answers.shift();
for (answers of [[false], [true, false]]) {
  assert.equal(tryCascadeDelete([0]), false);
  assert.equal(JSON.stringify(state.data), before);
  assert.equal(state.dirty, false);
}
answers = [true, true];
assert.equal(tryCascadeDelete([0]), true);
for (const rows of Object.values(state.data)) {
  assert.equal(rows.length, 1);
  assert.equal(rows[0]["JOB No"], "26DS002");
}
assert.ok(state.auditActions.has("delete_order"));
''')

    def test_terms_enforce_total_and_reference_protection_then_rename_in_place(self):
        self.run_js(self.harness() + r'''
state.data["开票记录"].push({"记录ID":"invoice-1", "JOB No":"26BS001", "款类":"预付款"});
state.data["回款记录"].push({"记录ID":"payment-1", "JOB No":"26BS001", "款类":"预付款"});
const before = JSON.stringify(state.data);
openEntryModal("付款条件", {job:"26BS001", returnToOrder:true});
fillTerms([{rid:"term-1", kind:"预付款", ratio:90, days:0, trigger:"合同生效后", desc:"少于100"}]);
commitPaymentTermsEntry();
assert.ok(errors.some(e => e.includes("100%")));
assert.equal(JSON.stringify(state.data), before);
fillTerms([{kind:"发货款", ratio:100, days:0, trigger:"开票后", desc:"删除已引用款类"}]);
errors = []; commitPaymentTermsEntry();
assert.ok(errors.some(e => e.includes("不能直接删除")));
assert.equal(JSON.stringify(state.data), before);
fillTerms([{rid:"term-1", kind:"发货款", ratio:100, days:30, trigger:"开票后", desc:"改名"}]);
errors = []; commitPaymentTermsEntry();
assert.deepEqual(errors, []);
assert.equal(state.data["付款条件"][0]["记录ID"], "term-1");
assert.equal(state.data["开票记录"][0]["款类"], "发货款");
assert.equal(state.data["回款记录"][0]["款类"], "发货款");
assert.deepEqual(focused, ["26BS001", "付款条件"]);
assert.equal(state.tab, "订单中心");
assert.ok(state.auditActions.has("edit_payment_terms"));
''')

    def test_new_order_returns_to_center_and_keeps_existing_orders(self):
        self.run_js(self.harness() + self.functions("commitNewOrder") + r'''
const closeNewOrder = () => {};
commitNewOrder({job:"26DS003", customer:"新客户", batches:[{id:"batch", name:"首批"}],
  devices:[{model:"NEW-MODEL", qty:2, batchId:"batch", price:100}], terms:[]});
assert.deepEqual(focused, ["26DS003"]);
assert.equal(state.tab, "订单中心");
assert.equal(state.data["合同订单"].length, 2);
assert.equal(state.data["合同订单"][0]["JOB No"], "26BS001");
assert.equal(state.data["设备台账"].filter(r => r["JOB No"] === "26DS003").length, 2);
assert.ok(state.auditActions.has("new_order"));
''')


if __name__ == "__main__":
    unittest.main()
