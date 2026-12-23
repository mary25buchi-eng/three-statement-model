"""Rebuild the model in Python from the Assumptions sheet and compare it with the workbook.

Needs openpyxl. Reads the values Excel last saved, so save the workbook first.
Also prints the result for all three scenarios.
"""
from pathlib import Path

from openpyxl import load_workbook

wb = load_workbook(Path(__file__).parent / "three_statement_model.xlsx", data_only=True)
a = wb["Assumptions"]
v = {name: a[f"B{row}"].value for name, row in dict(
    dep=20, capex=21, dso=22, dio=23, dpo=24, tax=25, interest=26,
    repay=27, payout=28, equity_cost=29, equity_share=30, growth=31).items()}
wacc = v["equity_share"] * v["equity_cost"] + (1 - v["equity_share"]) * v["interest"] * (1 - v["tax"])


def run(scenario):
    """Return closing cash, final-year EBIT, enterprise value and the worst balance difference."""
    def driver(first_row):
        return [a[f"{c}{first_row + scenario}"].value for c in "CDEFG"]

    revenue, cash, ar, inv, ppe, ap, debt, equity = 12000, 1500, 1480, 900, 4000, 800, 2500, 4580
    value = worst = 0
    for year, (g, gm, opex) in enumerate(zip(driver(6), driver(10), driver(14)), start=1):
        revenue *= 1 + g
        cogs = revenue * (1 - gm)
        depreciation, capex = ppe * v["dep"], revenue * v["capex"]
        ebit = revenue - cogs - revenue * opex - depreciation
        pbt = ebit - debt * v["interest"]
        net = pbt - max(0, pbt) * v["tax"]
        dividends = max(0, net) * v["payout"]
        new_ar, new_inv, new_ap = revenue * v["dso"] / 365, cogs * v["dio"] / 365, cogs * v["dpo"] / 365
        working_capital = (ar - new_ar) + (inv - new_inv) + (new_ap - ap)
        repaid = min(debt, v["repay"])
        cash += net + depreciation + working_capital - capex - repaid - dividends
        ar, inv, ap = new_ar, new_inv, new_ap
        ppe += capex - depreciation
        debt -= repaid
        equity += net - dividends
        worst = max(worst, abs(cash + ar + inv + ppe - ap - debt - equity))
        fcf = ebit * (1 - v["tax"]) + depreciation - capex + working_capital
        value += fcf / (1 + wacc) ** year
    value += fcf * (1 + v["growth"]) / (wacc - v["growth"]) / (1 + wacc) ** year
    return cash, ebit, value, worst


names = {1: "Base", 2: "Upside", 3: "Downside"}
print(f"WACC {wacc:.1%}\n\nScenario   Cash 2030   EBIT 2030   Enterprise value ($000)")
for n, name in names.items():
    cash, ebit, value, worst = run(n)
    assert worst < 0.001, f"{name} does not balance"
    print(f"{name:<9}{cash:>11,.0f}{ebit:>12,.0f}{value:>13,.0f}")

cash, ebit, value, _ = run(a["B3"].value)
pairs = [("Closing cash", cash, wb["Balance Sheet"]["G5"].value),
         ("EBIT", ebit, wb["Income Statement"]["G10"].value),
         ("Enterprise value", value, wb["Valuation"]["B15"].value)]
print(f"\nWorkbook check ({names[a['B3'].value]})")
failed = 0
for name, rebuilt, workbook in pairs:
    ok = abs(rebuilt - workbook) < 0.01
    failed += not ok
    print(f"{'PASS' if ok else 'FAIL'}  {name}: {workbook:,.2f}")
raise SystemExit(1 if failed else 0)
