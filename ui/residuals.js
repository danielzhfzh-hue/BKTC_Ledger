"use strict";

// Only the database can apply an adjustment. The client sends row keys, never an amount.
window.ResidualUI = (() => {
  const modes = {writeoff: "核销", carry: "并入下次回款", defer: "暂缓处理", undo: "撤销"};
  const fields = ["识别上限", "单笔核销上限", "每单累计上限"];
  const codes = ["RMB", "USD", "JPY", "EUR"];
  const limitsKey = "尾差限额（分）";
  const amount = (cents, currency) => (currency === "RMB" ? "CNY" : currency) + " " +
    (cents / 100).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2});
  const sum = rows => rows.reduce((value, row) => value + row.cents, 0);

  function renderLimits() {
    const limits = state.rules?.[limitsKey];
    $("tailLimits").innerHTML = codes.map(code => {
      const row = limits?.[code] || (code === "RMB" ? [100, 100, 500] : [0, 0, 0]);
      return '<div class="tail-limit"><b>' + code + '</b>' + fields.map((field, i) =>
        '<label>' + field + '<input type="number" min="0" max="10000000" step="0.01" required data-limit="' +
        code + '" value="' + (Number(row[i]) / 100).toFixed(2) + '"></label>').join("") + '</div>';
    }).join("");
  }

  function readLimits() {
    const limits = {};
    for (const code of codes) {
      const inputs = [...$("tailLimits").querySelectorAll('[data-limit="' + code + '"]')];
      limits[code] = inputs.map(input => input.validity.valid ? Math.round(input.valueAsNumber * 100) : -1);
    }
    return limits;
  }

  function banner(order, workspace) {
    const rows = (workspace.residuals || []).filter(row => row.job === order.job && row.key);
    const history = (workspace.adjustments || []).filter(row => row.job === order.job);
    if (!rows.length && !history.length) return "";
    const summary = rows.length ? rows.length + " 笔尾差待核对 · " + amount(sum(rows), order.currency)
      : order.writeoff && !order.billed_balance ? "已开票部分已结清（含尾差核销）" : "尾差处理记录";
    const label = rows.length ? "处理尾差" : "查看记录";
    return '<div class="tail-banner"><div><b>' + esc(summary) + '</b><small>实际回款不变　已核销 ' +
      esc(amount(Math.round(order.writeoff * 100), order.currency)) + '　开票净余额 ' +
      esc(amount(Math.round(order.billed_balance * 100), order.currency)) + '</small></div>' +
      '<button data-tail-job="' + esc(order.job) + '">' + label + '</button></div>';
  }

  function historyHtml(entries) {
    if (!entries.length) return "";
    return '<h4>处理记录</h4>' + [...entries].reverse().map(row =>
      '<div class="tail-history"><div><b>' + esc([row.batch, row.kind, modes[row.mode],
        amount(row.cents, row.currency), row.closed || "有效"].join(" · ")) + '</b><small>' +
        esc([row.at.replace("T", " "), row.operator, row.reason, row.note, row.review && "复核 " + row.review]
          .filter(Boolean).join(" · ")) + '</small>' + (row.closed ? '<small>' +
        esc([row.closed_at, row.closed_by, row.close_reason].join(" · ")) + '</small>' : "") +
      '</div>' + (row.closed ? "" : '<button type="button" data-undo="' + esc(row.id) + '">撤销</button>') + '</div>').join("");
  }

  function open(job, workspace, refresh) {
    if (state._saving || state._quoteSaving || state.dirty || state.quoteDirty)
      return toast("请先保存当前修改，再处理尾差", "error");
    const revision = state.databaseInfo.revision, store = state.storePath;
    const order = workspace.orders.find(x => x.job === job);
    if (!order) return;
    const rows = workspace.residuals.filter(row => row.job === job && row.key);
    const history = workspace.adjustments.filter(row => row.job === job);
    const currency = order.currency;
    const fmt = n => esc(amount(n, currency));
    const dialog = document.createElement("dialog");
    dialog.className = "tail-dialog";
    dialog.setAttribute("aria-labelledby", "tailTitle");
    const future = new Date(workspace.as_of + "T00:00:00Z");
    future.setUTCDate(future.getUTCDate() + 7);
    dialog.innerHTML = `<div class="tail-heading"><div><small>${esc(job)} · ${esc(order.customer)}</small>
      <h2 id="tailTitle">尾差处理</h2></div><button type="button" data-close aria-label="关闭">×</button></div>
      <div class="tail-content">${rows.length ? `
      <table><thead><tr><th>批次 / 款类</th><th>合同分摊</th><th>已开票</th><th>实际回款</th><th>差额</th></tr></thead>
      <tbody>${rows.map((row, i) => `<tr><td><label><input type="checkbox" checked data-row="${i}">
      ${esc(row.batch)} · ${esc(row.kind)}</label>${row.review ? '<small>到期复核 ' + esc(row.review) + '</small>' : ''}</td>
      <td>${fmt(row.contract)}</td><td>${fmt(row.billed)}</td><td>${fmt(row.paid)}</td><td><b>${fmt(row.cents)}</b></td></tr>`).join("")}</tbody></table>
      <div class="tail-total"><span>本次选中</span><b id="tailTotal"></b></div>
      <small>单笔上限 ${fmt(rows[0].single)}　订单累计上限 ${fmt(rows[0].aggregate)}　已核销 ${fmt(Math.round(order.writeoff * 100))}</small>
      <div class="tail-options"><label>处理方式<select id="tailMode">
      <option value="writeoff">核销 · 不再追收</option><option value="carry">并入下次回款</option>
      <option value="defer">暂缓处理</option></select></label>
      <label>处理原因<select id="tailReason"><option value="四舍五入差异">四舍五入差异</option><option value="分批付款尾差">分批付款尾差</option>
      <option value="客户付款取整">客户付款取整</option><option value="财务确认免收">财务确认免收</option><option value="其他">其他</option></select></label></div>
      <label id="tailReviewBox" hidden>复核日期<input id="tailReview" type="date" data-date-enhanced="true" value="${future.toISOString().slice(0,10)}"></label>
      <label>备注<input id="tailNote" maxlength="240" placeholder="选填，可记录财务确认依据或凭证号"></label>
      <label id="tailFinanceBox"><input id="tailFinance" type="checkbox"> 已与财务确认所选尾差无需追收</label>
      <p id="tailHint"></p>` : ""}
      ${historyHtml(history)}</div><div class="tail-footer"><span id="tailError" role="alert"></span>
      <button type="button" data-close>关闭</button>${rows.length ? '<button id="tailSubmit" class="primary">确认处理</button>' : ''}</div>`;
    document.body.append(dialog);
    const checked = () => [...dialog.querySelectorAll("[data-row]:checked")].map(input => rows[Number(input.dataset.row)]);
    let busy = false;
    function update() {
      if (!rows.length) return;
      const selected = checked(), total = sum(selected), mode = $("tailMode").value;
      const writeoff = mode === "writeoff";
      const over = selected.some(r => r.cents > r.single) || total + Math.round(order.writeoff * 100) > rows[0].aggregate;
      $("tailFinanceBox").hidden = !writeoff;
      $("tailReviewBox").hidden = writeoff;
      $("tailTotal").textContent = selected.length + " 笔 · " + amount(total, currency);
      $("tailHint").textContent = writeoff ? "仅冲减已开票待收余额，保留合同、发票及实收记录。不会生成财务凭证。"
        : "保留应收余额，复核日重新提醒。实际收款后请在原批次登记回款，不会自动挪用其他款项。";
      $("tailError").textContent = writeoff && over ? "超过快捷核销上限，请交财务处理" : "";
      $("tailSubmit").disabled = busy || !selected.length || (writeoff && (over || !$("tailFinance").checked));
      $("tailSubmit").textContent = "确认" + modes[mode] + " " + amount(total, currency);
    }
    async function submit(request, question) {
      if (busy || !confirm(question)) return;
      if (state.dirty || state._saving || state.storePath !== store || state.databaseInfo.revision !== revision) {
        $("tailError").textContent = "数据已变化，请关闭后重新核对";
        return;
      }
      busy = state._saving = true;
      dialog.inert = true;
      try {
        const result = await call("process_residuals", {...request, job, confirmed:true}, revision, store);
        applyBackendState(result);
        await refresh();
        dialog.close();
        toast("尾差处理已保存，已记录审计。请重新导出台账。", "ok");
      } catch (error) {
        $("tailError").textContent = String(error);
      } finally {
        busy = state._saving = false;
        dialog.inert = false;
      }
    }
    dialog.addEventListener("input", event => {
      if (event.target.matches("[data-row],#tailMode")) $("tailFinance").checked = false;
      update();
    });
    dialog.addEventListener("click", event => {
      if (busy) return;
      const button = event.target.closest("button");
      if (!button) return;
      if (button.hasAttribute("data-close")) return dialog.close();
      if (button.dataset.undo) {
        const item = history.find(row => row.id === button.dataset.undo);
        const note = prompt("请填写撤销原因");
        if (!note?.trim()) return;
        return submit({mode:"undo", id:item.id, note}, "撤销 " + item.batch + " 的" + modes[item.mode] + "，按最新余额重新计算？");
      }
      if (button.id !== "tailSubmit") return;
      const mode = $("tailMode").value, reason = $("tailReason").value, note = $("tailNote").value.trim();
      const review = $("tailReview").value;
      if (reason === "其他" && !note) { $("tailError").textContent = "请填写原因"; return; }
      if (mode !== "writeoff" && (!review || review <= workspace.as_of)) {
        $("tailError").textContent = "复核日期须晚于今天"; return;
      }
      submit({mode, reason, note, review, keys:checked().map(r => r.key), finance_confirmed:$("tailFinance").checked},
        job + " · " + $("tailTotal").textContent + "\n" + (mode === "writeoff" ?
          "确认核销？实际回款不变，本次操作将记入审计。" : "确认" + modes[mode] + "，于 " + review + " 复核？"));
    });
    dialog.addEventListener("cancel", e => { if (busy) e.preventDefault(); });
    dialog.addEventListener("close", () => dialog.remove(), {once:true});
    update();
    dialog.showModal();
  }
  return {open, banner, renderLimits, readLimits};
})();
