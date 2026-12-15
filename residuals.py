"""Small invoiced balances. All persisted limits and decisions are in minor units."""
import hashlib
import json
import uuid
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

HISTORY = "尾差处理记录"
LIMITS = "尾差限额（分）"
DEFAULT_LIMITS = {"RMB": [100, 100, 500]}
MODES = {"writeoff": "核销", "carry": "并入下次回款", "defer": "暂缓处理"}
REASONS = ("四舍五入差异", "分批付款尾差", "客户付款取整", "财务确认免收", "其他")


def cents(amount):
    return int((Decimal(str(round(amount, 8))) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def limits(rules, currency):
    values = rules.get(LIMITS, DEFAULT_LIMITS)
    if not isinstance(values, dict):
        raise ValueError("尾差限额格式错误")
    for key, row in values.items():
        if (key not in ("RMB", "USD", "JPY", "EUR") or not isinstance(row, list) or len(row) != 3
                or any(type(n) is not int or n < 0 or n > 10**9 for n in row) or row[1] > row[0]):
            raise ValueError("尾差限额应为非负金额，单笔核销上限不能超过识别上限")
    return values.get("RMB" if currency == "CNY" else currency, [0, 0, 0])


def current(history):
    return {r["key"]: r for r in history if not r.get("closed")}


def reconcile(job, order_id, currency, batch, kind, amounts, rules, active, today):
    """Return a review row only for a verified invoice shortfall after payment."""
    billed, paid, contract = (cents(amounts[k]) for k in ("已开", "已回", "应收"))
    gap = billed - paid
    if not batch or amounts["allocated"] or amounts["inv_bad"] or paid <= 0 or gap <= 0 or not amounts["invoice_ids"]:
        return None
    identify, single, aggregate = limits(rules, currency)
    source = [job, order_id, currency, batch, kind, billed, paid, contract,
              sorted(amounts["invoice_ids"]), sorted(amounts["payment_ids"])]
    key = hashlib.sha256(json.dumps(source, ensure_ascii=False).encode()).hexdigest()
    decision = active.get(key)
    # Keep a previous decision even when the operator later lowers a limit.
    if not decision and (gap > identify or abs(billed - contract) > identify):
        return None
    status = "待处理"
    if decision:
        status = MODES[decision["mode"]]
        if decision["mode"] != "writeoff" and decision["review"] <= today.isoformat():
            status = "到期复核"
    return dict(key=key, job=job, batch=batch, kind=kind, currency=currency,
                billed=billed, paid=paid, contract=contract, cents=gap, amount=gap / 100,
                status=status, single=single, aggregate=aggregate,
                review=decision["review"] if decision else "")


def close(record, action, operator, reason):
    record.update(closed=action, closed_by=operator, closed_at=datetime.now().isoformat(timespec="seconds"),
                  close_reason=reason)


def apply(rules, rows, request, operator):
    """Validate against rows recomputed inside the database write transaction."""
    if not isinstance(request, dict) or request.get("confirmed") is not True:
        raise ValueError("请确认本次尾差操作")
    history = rules.setdefault(HISTORY, [])
    job = request.get("job")
    mode = request.get("mode")
    note = str(request.get("note") or "").strip()
    if not job or len(note) > 240:
        raise ValueError("请选择订单，备注限 240 字")
    if mode == "undo":
        row = next((r for r in history if r["job"] == job and r["id"] == request.get("id")), None)
        if not row or row.get("closed") or not note:
            raise ValueError("请选择有效记录并填写撤销原因")
        close(row, "已撤销", operator, note)
        return
    keys = request.get("keys")
    if (mode not in MODES or not isinstance(keys, list) or not keys or
            not all(isinstance(k, str) for k in keys) or len(set(keys)) != len(keys)):
        raise ValueError("请选择不重复的尾差和处理方式")
    selected = [r for r in rows if r["job"] == job and r.get("key") in keys
                and r["status"] in ("待处理", "到期复核")]
    if len(selected) != len(keys):
        raise ValueError("尾差已处理或金额有变，请重新核对")
    reason = request.get("reason")
    if reason not in REASONS or (reason == "其他" and not note):
        raise ValueError("请选择原因，选择其他时须填写备注")
    active = current(history)
    review = ""
    if mode == "writeoff":
        if request.get("finance_confirmed") is not True:
            raise ValueError("核销前须确认财务已同意免收")
        _, single, aggregate = limits(rules, selected[0]["currency"])
        used = sum(r["cents"] for r in active.values() if r["job"] == job and r["mode"] == mode)
        if any(r["cents"] > single for r in selected) or used + sum(r["cents"] for r in selected) > aggregate:
            raise ValueError("超出单笔或订单累计快捷核销上限，请交财务处理")
    else:
        review = date.fromisoformat(str(request.get("review") or "")).isoformat()
        if review <= date.today().isoformat():
            raise ValueError("请设置晚于今天的复核日期")
    for row in selected:
        if row["key"] in active:
            close(active[row["key"]], "已复核", operator, reason)
        entry = {k: row[k] for k in ("key", "job", "batch", "kind", "currency", "billed", "paid", "contract", "cents")}
        history.append(dict(entry, id=uuid.uuid4().hex, mode=mode, review=review, reason=reason,
                            note=note, operator=operator, at=datetime.now().isoformat(timespec="seconds"),
                            finance_confirmed=mode == "writeoff"))
