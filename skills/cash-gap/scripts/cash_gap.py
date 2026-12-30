"""How much of your own money a contract needs, month by month, before the client's money covers it."""
import sys
from collections import defaultdict

from report import CaseError, main, number

NOTE = ("Simple model: a month has 30 days, costs are paid in the middle of the month plus supplier credit, invoices go out at month end. "
        "Taxes, bank limits and currency changes are not included. Check the payment terms against the contract text.")


def events(c, late_days=0, advance=True):
    cost, value = c["monthly_cost"], c["monthly_value"]
    price = sum(value)
    adv = price * number(c, "advance_percent", 0, 100, 0) / 100 if advance else 0.0
    ret_pct, cap = number(c, "retention_percent", 0, 100, 0), price * number(c, "retention_cap_percent", 0, 100, 100) / 100
    wait = number(c, "certification_days", 0, 365) + number(c, "payment_days", 0, 365) + late_days
    out, left, held = [], adv, 0.0
    if adv:
        out.append((number(c, "advance_received_day", 0, 365, 0), adv, "Advance payment"))
    recover = number(c, "advance_recovery_percent", 0, 100, number(c, "advance_percent", 0, 100, 0)) / 100
    n = len(value)
    for m, (k, v) in enumerate(zip(cost, value), 1):
        if k:
            out.append((30 * m - 15 + number(c, "supplier_credit_days", 0, 365, 0), -float(k), f"Costs of month {m}"))
        back = min(left, v * recover) if m < n else left           # what is left of the advance goes with the last invoice
        keep = min(v * ret_pct / 100, max(cap - held, 0.0))
        left, held = left - back, held + keep
        if v or back:
            out.append((30 * m + wait, v - back - keep, f"Invoice of month {m}"))
    if held:
        first = number(c, "retention_released_at_completion_percent", 0, 100, 50) / 100
        out.append((30 * n + wait, held * first, "Retention, first part"))
        out.append((30 * n + 30 * number(c, "defects_period_months", 0, 120, 12) + wait, held * (1 - first), "Retention, second part"))
    return sorted(out, key=lambda e: (e[0], e[1])), adv, held       # on one day money goes out before it comes in


def walk(ev, rate):
    bal, low, low_day, cost, last, day_ok = 0.0, 0.0, 0, 0.0, 0, 0
    rows = []
    for d, a, what in ev:
        cost += max(-bal, 0.0) * rate / 100 / 365 * (d - last)
        bal, last = bal + a, d
        rows.append((d, what, a, bal))
        if bal < low - 1e-9:
            low, low_day = bal, d
    for d, _, _, b in reversed(rows):
        if b < -1e-6:
            break
        day_ok = d
    return rows, -low, low_day, cost, bal, day_ok


def run(c):
    cost, value = c.get("monthly_cost"), c.get("monthly_value")
    for k, v in (("monthly_cost", cost), ("monthly_value", value)):
        if not isinstance(v, list) or not v or any(isinstance(x, bool) or not isinstance(x, (int, float)) or x < 0 for x in v):
            raise CaseError(f"'{k}' must be a list of monthly amounts, zero or more.")
    if len(cost) != len(value):
        raise CaseError("Give the same number of months for cost and value.")
    if not sum(value):
        raise CaseError("The contract value is zero.")
    rate = number(c, "loan_rate_percent", 0, 200, 0)
    ev, adv, held = events(c)
    rows, peak, peak_day, fin, end, ok = walk(ev, rate)
    margin = sum(value) - sum(cost)
    table = []
    for name, late, with_adv in (("As in the contract", 0, True), ("Every payment 30 days late", 30, True), ("Every payment 60 days late", 60, True), ("Without the advance", 0, False)):
        if name == "Without the advance" and not adv:
            continue
        _, p, pd, f, _, o = walk(events(c, late, with_adv)[0], rate)
        table.append({"Case": name, "Own money needed": round(p, 2), "Largest gap on day": pd, "Loan cost": round(f, 2), "Margin after loan cost": round(margin - f, 2),
                      "Balance stays positive from day": o if o else "never" if p else 0})
    monthly = defaultdict(lambda: [0.0, 0.0])
    for d, _, a, _ in rows:
        monthly[max(1, -(-d // 30))][a > 0] += a
    run_bal, by_month = 0.0, []
    for m in range(1, max(monthly) + 1):
        o, i = monthly[m]
        run_bal += o + i
        by_month.append({"Month": m, "Paid out": round(-o, 2), "Received": round(i, 2), "Balance at month end": round(run_bal, 2)})
    s = {"Contract price": round(float(sum(value)), 2), "Planned cost": round(float(sum(cost)), 2), "Planned margin": round(margin, 2), "Advance": round(adv, 2),
         "Retention held": round(held, 2), "Own money needed at the worst moment": round(peak, 2), "Worst moment, day": peak_day,
         "Own money, % of the price": round(100 * peak / sum(value), 1),
         "Pays itself back": f"yes, the balance stays positive from day {ok}" if ok and peak else "own money is not needed" if not peak else "no, costs are higher than the price",
         "Loan cost": round(fin, 2), "Margin after loan cost": round(margin - fin, 2)}
    return s, {"Cases": table, "By month": by_month, "Cash events": [{"Day": d, "Event": w, "Amount": round(a, 2), "Balance": round(b, 2)} for d, w, a, b in rows]}


if __name__ == "__main__":
    sys.exit(main(run, "Contract cash gap", NOTE))
