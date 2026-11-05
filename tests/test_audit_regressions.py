"""Regression coverage for the four confirmed ERP audit data-loss defects."""
import copy
import json
import pathlib
import shutil
import subprocess
import tempfile
import unittest

import database
import erp_store
import quotation
from openpyxl import load_workbook
from tests.test_database import sample_data


REPO = pathlib.Path(__file__).resolve().parents[1]


@unittest.skipUnless(shutil.which("node"), "Node.js is required")
class AuditFrontendTests(unittest.TestCase):
    def setUp(self):
        self.source = (REPO / "ui/app.js").read_text(encoding="utf-8")

    def functions(self, *names):
        chunks = []
        for name in names:
            marker = f"function {name}("
            start = self.source.find(marker)
            if start < 0:
                continue
            if self.source[max(0, start - 6):start] == "async ":
                start -= 6
            end = self.source.index("\n}", start) + 2
            chunks.append(self.source[start:end])
        return "\n".join(chunks)

    def run_js(self, script):
        result = subprocess.run(
            ["node"],
            input='const assert = require("node:assert/strict");\n' + script,
            cwd=REPO, capture_output=True, text=True, encoding="utf-8",
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout

    def grid_script(self):
        return r'''
const state = {tab:"T", filter:"shown", colFilters:{}, sortBy:{},
  selection:new Set(), anchor:null, data:{T:[
    {"记录ID":"A", value:"A", rank:1, tag:"shown"},
    {"记录ID":"B", value:"B", rank:2, tag:"hidden"},
    {"记录ID":"C", value:"C", rank:3, tag:"shown"},
  ]}};
const DEFAULT_TABLE_SORT = {};
const fieldsOf = () => [{name:"value", type:"text"}, {name:"rank", type:"number"}];
const applySelectionClasses = () => {}, currentContext = () => ({job:"JOB"});
let nextId = 0, clipboard;
const newLocalId = () => "new-" + (++nextId);
const updateRec = (table, index, field, value) => {state.data[table][index][field] = value;};
const markAuditAction = () => {}, recomputeDerived = () => {}, renderGrid = () => {};
const renderCounts = () => {}, toast = () => {};
const val = (record, field) => record[field];
const navigator = {clipboard:{writeText:async value => {clipboard = value;}}};
''' + self.functions("visibleRows", "selectedRowIndexes", "selectRow", "pasteGrid", "copySelection")

    def test_range_selection_follows_filtered_and_sorted_display(self):
        for direction in (1, -1):
            with self.subTest(direction=direction):
                self.run_js(self.grid_script() + f'''
state.sortBy.T = {{field:"rank", dir:{direction}}};
const displayed = visibleRows("T");
selectRow(displayed[0], false);
selectRow(displayed[1], true);
assert.deepEqual([...state.selection], displayed.map(i => state.data.T[i]["记录ID"]));
copySelection("T");
assert.equal(clipboard, "value\\trank\\n" + displayed.map(i =>
  state.data.T[i].value + "\\t" + state.data.T[i].rank).join("\\n"));
''')

    def test_range_selection_includes_virtual_rows_and_handles_missing_anchor(self):
        self.run_js(self.grid_script() + r'''
state.data.T = Array.from({length:650}, (_, i) => ({
  "记录ID":"record-" + i, value:String(i), rank:i, tag:i % 2 ? "hidden" : "shown",
}));
state.sortBy.T = {field:"rank", dir:-1};
selectRow(648, false);
selectRow(0, true);
assert.equal(state.selection.size, 325);
assert.equal(state.selection.has("record-1"), false);
// A hidden/deleted anchor must not expand into unrelated rows.
state.selection.clear();
state.filter = "";
selectRow(1, false);
state.filter = "shown";
selectRow(4, true);
assert.equal(state.anchor, "record-4");
assert.equal(state.selection.has("record-3"), false);
assert.deepEqual(selectedRowIndexes().map(i => state.data.T[i]["记录ID"]), ["record-4"]);
''')

    def test_checkbox_selection_uses_record_identity_for_bulk_actions(self):
        handler = self.source[self.source.index('$("gridBody").addEventListener("change",'):
                              self.source.index("function selectRow(")]
        self.run_js(self.grid_script() + r'''
let change;
const $ = () => ({addEventListener:(event, handler) => {change = handler;}});
const updateMoveInButton = () => {};
''' + handler + r'''
const row = {dataset:{ri:"2"}, classList:{toggle:() => {}}};
const target = {type:"checkbox", checked:true,
  closest:selector => selector === "tr" ? row : {}};
change({target});
state.data.T.reverse();
copySelection("T");
assert.equal(clipboard, "value\trank\nC\t3");
''')

    def test_paste_snapshots_visible_order_and_appends_beyond_visible_end(self):
        self.run_js(self.grid_script() + r'''
state.sortBy.T = {field:"rank", dir:-1};
pasteGrid("T", 2, 1, "changed-C\nchanged-A\nnew-row");
assert.equal(state.data.T[2].value, "changed-C");
assert.equal(state.data.T[0].value, "changed-A");
assert.equal(state.data.T[1].value, "B", "hidden record must remain unchanged");
assert.equal(state.data.T.length, 4);
assert.equal(state.data.T[3].value, "new-row");
assert.equal(state.data.T[3]["JOB No"], "JOB");
state.filter = "";
state.data.T = state.data.T.slice(0, 3);
// Editing the sort key must not move subsequent paste targets.
pasteGrid("T", 2, 2, "0\n8\n9");
assert.deepEqual(state.data.T.map(row => row.rank), ["9", "8", "0"]);
''')

    def test_hidden_selection_cannot_be_copied_duplicated_or_deleted(self):
        toolbar = self.source[self.source.index('document.querySelectorAll(".toolbar [data-act]")'):
                              self.source.index("function tryCascadeDelete(")]
        self.run_js(self.grid_script() + r'''
const buttons = {};
const document = {querySelectorAll:() => ["del", "dup"].map(act => ({
  dataset:{act}, addEventListener:(event, handler) => {buttons[act] = handler;}
}))};
''' + toolbar + r'''
// Select before filtering, then hide that record without clearing state manually.
state.filter = "";
selectRow(1, false);
state.filter = "shown";
copySelection("T");
assert.equal(clipboard, undefined);
buttons.dup();
buttons.del();
assert.deepEqual(state.data.T.map(row => row["记录ID"]), ["A", "B", "C"]);
''')

    def test_selection_survives_reordering_and_bulk_actions_keep_record_identity(self):
        toolbar = self.source[self.source.index('document.querySelectorAll(".toolbar [data-act]")'):
                              self.source.index("function tryCascadeDelete(")]
        self.run_js(self.grid_script() + r'''
const buttons = {};
const document = {querySelectorAll:() => ["del", "dup"].map(act => ({
  dataset:{act}, addEventListener:(event, handler) => {buttons[act] = handler;}
}))};
''' + toolbar + r'''
selectRow(2, false);
state.data.T.reverse();
copySelection("T");
assert.equal(clipboard, "value\trank\nC\t3");
buttons.dup();
assert.equal(state.data.T.length, 4);
assert.equal(state.data.T.filter(row => row.value === "C").length, 2);
buttons.del();
assert.deepEqual(state.data.T.map(row => row["记录ID"]), ["C", "B", "A"]);
''')

    def quote_script(self):
        return r'''
const quoteCopy = value => JSON.parse(JSON.stringify(value));
const state = {storePath:"synthetic.db", currentQuotation:{quote_id:""}, quoteDirty:true};
let form = {customer:"before-save", items:[{item_id:"line-1", quantity:1}], payment_items:[]};
let finish, submitted, metadata, exports = 0;
const elements = {btnQuoteSave:{disabled:false}, quoteSearch:{value:""}};
const $ = id => elements[id];
const readQuoteForm = () => ({quote_id:state.currentQuotation.quote_id || "", ...quoteCopy(form)});
const call = (method, value) => {
  if (method === "save_quotation") {
    submitted = value;
    return new Promise(resolve => {finish = resolve;});
  }
  if (method === "export_quotation") {exports++; return Promise.resolve({path:"synthetic.xlsx"});}
  if (method === "open_path") return Promise.resolve();
  throw new Error(method);
};
const applyBackendState = result => {metadata = result;};
const applyQuotationToForm = (value, dirty) => {
  state.currentQuotation = quoteCopy(value);
  form = quoteCopy(value); delete form.quote_id;
  state.quoteDirty = dirty;
};
const setQuoteDirty = dirty => {state.quoteDirty = dirty;};
const loadQuotations = async () => {};
const setStatus = () => {}, toast = () => {}, confirm = () => true;
''' + self.functions("saveQuotation", "exportQuotation")

    def test_quote_save_preserves_later_input_and_attaches_new_header_id(self):
        self.run_js(self.quote_script() + r'''
(async () => {
  const pending = saveQuotation(true);
  form.customer = "edited-while-saving";
  form.items[0].quantity = 3;
  assert.equal(submitted.customer, "before-save");
  finish({quotation:{...submitted, quote_id:"saved-id", quote_no:"Q1"}, revision:2});
  assert.equal(await pending, false, "there are still unsaved edits");
  assert.equal(form.customer, "edited-while-saving");
  assert.equal(form.items[0].quantity, 3);
  assert.equal(state.currentQuotation.quote_id, "saved-id");
  assert.equal(state.quoteDirty, true);
  assert.equal(metadata.revision, 2);
  assert.equal(elements.btnQuoteSave.disabled, false);
  const retry = saveQuotation(true);
  assert.equal(submitted.quote_id, "saved-id", "retry must update the same quotation");
  assert.equal(submitted.customer, "edited-while-saving");
  finish({quotation:{...submitted, quote_no:"Q1"}, revision:3});
  assert.equal(await retry, true);
  assert.equal(state.quoteDirty, false);
})().catch(error => {console.error(error); process.exitCode = 1;});
''')

    def test_adding_quote_line_during_first_save_retains_saved_identity(self):
        handler = self.source[self.source.index('$("btnQuoteAddItem").addEventListener('):
                              self.source.index('$("quoteList").addEventListener(')]
        self.run_js(self.quote_script() + r'''
let addLine;
elements.btnQuoteAddItem = {addEventListener:(event, handler) => {addLine = handler;}};
elements.quoteItemRows = {lastElementChild:null};
const readQuoteItems = () => quoteCopy(form.items);
const renderQuoteItems = items => {form.items = quoteCopy(items);};
''' + handler + r'''
(async () => {
  const pending = saveQuotation(true);
  addLine();
  finish({quotation:{...submitted, quote_id:"saved-id", quote_no:"Q1"}, revision:2});
  await pending;
  assert.equal(form.items.length, 2);
  assert.equal(state.currentQuotation.quote_id, "saved-id");
  assert.equal(state.quoteDirty, true);
})().catch(error => {console.error(error); process.exitCode = 1;});
''')

    def test_clean_quote_save_applies_backend_normalization(self):
        self.run_js(self.quote_script() + r'''
(async () => {
  const pending = saveQuotation(true);
  finish({quotation:{...submitted, quote_id:"saved-id", customer:"normalized", quote_no:"Q1"}, revision:2});
  assert.equal(await pending, true);
  assert.equal(form.customer, "normalized");
  assert.equal(state.quoteDirty, false);
})().catch(error => {console.error(error); process.exitCode = 1;});
''')

    def test_quote_response_cannot_replace_another_draft_or_database(self):
        for change in ("draft", "database"):
            with self.subTest(change=change):
                mutate = ('state.currentQuotation = {quote_id:"different"};' if change == "draft"
                          else 'state.storePath = "different.db";')
                self.run_js(self.quote_script() + r'''
(async () => {
  const pending = saveQuotation(true);
''' + mutate + r'''
  form.customer = "other-work";
  finish({quotation:{...submitted, quote_id:"saved-id", quote_no:"Q1"}, revision:2});
  assert.equal(await pending, false);
  assert.equal(form.customer, "other-work");
  assert.equal(state.quoteDirty, true);
''' + ('  assert.equal(metadata, undefined);\n' if change == "database" else "") + r'''
})().catch(error => {console.error(error); process.exitCode = 1;});
''')

    def test_database_switch_waits_for_quote_save(self):
        self.run_js(self.quote_script() + r'''
state._quoteSaving = true;
state.quoteDirty = false;
let refreshed = false;
const document = {body:{inert:false}};
const refresh = async () => {refreshed = true;};
''' + self.functions("refreshWithFeedback") + r'''
(async () => {
  await refreshWithFeedback("different.db");
  assert.equal(refreshed, false);
  assert.equal(document.body.inert, false);
})().catch(error => {console.error(error); process.exitCode = 1;});
''')

    def test_export_waits_for_latest_quote_changes_to_be_saved(self):
        self.run_js(self.quote_script() + r'''
(async () => {
  const pending = exportQuotation();
  form.customer = "newer-input";
  finish({quotation:{...submitted, quote_id:"saved-id", quote_no:"Q1"}, revision:2});
  await pending;
  assert.equal(exports, 0);
  assert.equal(form.customer, "newer-input");
  assert.equal(state.quoteDirty, true);
})().catch(error => {console.error(error); process.exitCode = 1;});
''')

    def test_template_uses_current_form_and_saves_independent_children(self):
        handler = self.source[self.source.index('$("btnQuoteTemplate").addEventListener('):
                              self.source.index('$("btnQuoteAddItem").addEventListener(')]
        with tempfile.TemporaryDirectory() as tmp:
            path = pathlib.Path(tmp) / "quotes.db"
            database.save_database(path, sample_data(), backup=False, reason="database_created")
            original = database.save_quotation(path, {
                "quote_no": "AUDIT-Q1", "quote_date": "2026-11-05", "customer": "合成客户",
                "items": [{"model": "SYNTHETIC", "quantity": 1, "unit_price": 100}],
                "payment_items": [{"kind": "预付款", "ratio": 100}],
            }, backup=False)["quotation"]
            script = r'''
const quoteCopy = value => JSON.parse(JSON.stringify(value));
const state = {currentQuotation:ORIGINAL, quoteDirty:true};
let form = quoteCopy(state.currentQuotation), cloned, click, finish;
form.customer = "当前编辑的客户";
form.items[0].quantity = 2;
const readQuoteForm = () => quoteCopy(form);
const $ = () => ({addEventListener:(event, handler) => {click = handler;}});
let nextId = 0;
const newLocalId = () => "copy-" + (++nextId);
const call = async () => await new Promise(resolve => {finish = resolve;});
const quoteToday = () => "2026-11-05", confirm = () => true;
const applyQuotationToForm = (quote, dirty) => {cloned = quote; assert.equal(dirty, true);};
const toast = () => {};
'''.replace("ORIGINAL", json.dumps(original, ensure_ascii=False)) + handler + r'''
(async () => {
  const pending = click();
  // Input while the suggested number is loading must also survive.
  form.items[0].description = "等待编号期间输入";
  finish("AUDIT-Q2");
  await pending;
  assert.equal(cloned.customer, form.customer);
  assert.equal(cloned.items[0].quantity, 2);
  assert.equal(cloned.items[0].description, form.items[0].description);
  assert.notEqual(cloned.items[0].item_id, state.currentQuotation.items[0].item_id);
  assert.notEqual(cloned.payment_items[0].payment_item_id,
    state.currentQuotation.payment_items[0].payment_item_id);
  assert.equal(cloned.quote_id, "");
  assert.equal(state.currentQuotation.quote_id, ORIGINAL_ID);
  console.log(JSON.stringify(cloned));
})().catch(error => {console.error(error); process.exitCode = 1;});
'''.replace("ORIGINAL_ID", json.dumps(original["quote_id"]))
            clone = json.loads(self.run_js(script))
            saved = database.save_quotation(path, clone, backup=False)["quotation"]
            edited = copy.deepcopy(saved)
            edited["items"][0]["unit_price"] = 200
            updated = database.save_quotation(path, edited, backup=False)["quotation"]
            self.assertEqual(updated["items"][0]["unit_price"], 200)
            output = pathlib.Path(tmp) / "copied-quotation.xlsx"
            quotation.export_quotation_xlsx(updated, output)
            workbook = load_workbook(output)
            try:
                sheet = workbook["Quotation"]
                self.assertEqual(sheet["B4"].value, "AUDIT-Q2")
                self.assertEqual(sheet["A9"].value, "当前编辑的客户")
                self.assertEqual(sheet["E18"].value, 2)
                self.assertEqual(sheet["G18"].value, 200)
            finally:
                workbook.close()
            self.assertEqual(len(database.list_quotations(path)), 2)
            self.assertEqual(database.get_quotation(path, original["quote_id"]), original)
            self.assertTrue(database.verify_audit_chain(path)["ok"])


class AuditMasterDataTests(unittest.TestCase):
    def test_same_name_contacts_are_independent_and_edit_keeps_explicit_identity(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = pathlib.Path(tmp) / "contacts.db"
            database.save_database(path, sample_data(), backup=False, reason="database_created")
            contacts = []
            for suffix in ("甲", "乙"):
                customer = erp_store.save_master_record(path, "customer", {
                    "name": "合成客户" + suffix,
                }, backup=False)["record"]
                contact = erp_store.save_master_record(path, "contact", {
                    "customer_id": customer["customer_id"], "customer_name": customer["name"],
                    "name": "同名联系人", "phone": suffix,
                }, expected_revision=database.get_revision(path), backup=False)["record"]
                contacts.append(contact)
            first, second = contacts
            self.assertNotEqual(first["contact_id"], second["contact_id"])
            self.assertEqual(len(erp_store.list_master_data(path)["contacts"]), 2)
            edited = erp_store.save_master_record(path, "contact", {
                **first, "phone": "更新", "name": "新姓名",
            }, expected_revision=database.get_revision(path), backup=False)["record"]
            self.assertEqual(edited["contact_id"], first["contact_id"])
            actual = {row["contact_id"]: row for row in erp_store.list_master_data(path)["contacts"]}
            self.assertEqual(actual[second["contact_id"]], second)
            self.assertEqual(actual[first["contact_id"]]["phone"], "更新")
            self.assertTrue(database.verify_audit_chain(path)["ok"])


if __name__ == "__main__":
    unittest.main()
