"""Offline-Tests der Tages- und Jahresrenditen - ohne Netz, ohne echte Dateien."""
import sys
import tempfile
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import depot  # noqa: E402

ok = fail = 0


def check(name, cond):
    global ok, fail
    ok, fail = ok + bool(cond), fail + (not cond)
    print(("OK   " if cond else "FAIL ") + name)


class Log:
    def info(self, *_a): pass
    warning = error = info


def result(prices, bookings, wkn="x"):
    """bookings: (Tag, delta, fees, taxes, tv, Ertrag); liefert Tages- und Jahresrendite einer Anlage."""
    days = pd.date_range("2026-03-02", periods=len(prices))
    px = pd.DataFrame({"price": prices}, index=pd.MultiIndex.from_product([days, [wkn]], names=["date", "wkn"]))
    rows = [(days[t], wkn.upper(), "b", d, None, f, s, tv, i, None) for t, d, f, s, tv, i in bookings]
    cols = ["date", "wkn", "bank", "delta", "invest_divest", "fees", "taxes", "tv", "intdiv", "k"]
    log = Log()
    with tempfile.TemporaryDirectory() as tmp:
        file = str(Path(tmp) / "b.xlsx")
        pd.DataFrame(rows, columns=cols).to_excel(file, index=False)
        shares = depot.shares_from_bookings(depot.bookings_import(file, log), days[-1], log)
        values = depot.aggregate_banks(depot.values_from_shares_and_prices(shares, px))
        fees, taxes, income = [depot.aggregate_banks(f(file, log)) for f in
                               (depot.fees_import, depot.taxes_import, depot.interest_dividends_import)]
        tv = depot.transaction_value_complete(file, px, log)
    gains = depot.gains_losses_before_fees_taxes_day(values, tv)
    day = depot.yield_components_day(gains, fees, taxes, income, values, tv, px, log)
    account = depot.account_yield_year(values, income, fees, taxes)
    table = depot.profitability_year_table(day, values, account, log)
    year = depot.yield_components_year(day, values, account, log)
    excl = depot.yield_year_from_values_day(depot.yield_day_from_values_day(gains, values, tv, px, log), values, account, log)
    return table.loc[2026, wkn + "_yield"], table.loc[2026, wkn + "_days"], year.iloc[0], excl.iloc[0, 0]


def near(a, b):
    return abs(a - b) < 1e-9


r, n, y, e = result([100, 110, 99, 120], [(0, 10, None, None, -1000, None)])
check("1a Rendite = Kursverlauf (+20 %)", near(r, 0.2) and n == 4)
check("1b alle Berichte gleich", near(y["annual_yield_total"], 0.2) and near(y["annual_yield_price"], 0.2) and near(e, 0.2))
r, *_ = result([100, 110, 99, 120], [(0, 10, None, None, -1000, None), (1, 90, None, None, -9900, None)])
check("2 Nachkauf ändert Rendite nicht", near(r, 0.2))
r, n, *_ = result([100, 110, 121, 130], [(0, 10, None, None, -1000, None), (2, -10, None, None, 1210, None)])
check("3 Tag des Komplettverkaufs zählt, Haltetage nicht", near(r, 0.21) and n == 2)
r, *_ = result([100, 100, 100], [(0, 10, None, None, -1000, None), (1, None, -5, -10, None, 50)])
check("4 Ertrag, Gebühren, Steuern bezogen auf Vortageswert", near(r, 0.035))
r, *_ = result([1, 1, 1], [(0, 1000, None, None, None, None), (1, 9000, None, None, None, None), (2, -5000, None, None, None, None)])
check("5 Tagesgeld: Ein-/Auszahlung ohne Transaktionswert = 0 %", near(r, 0))
r, _, y, _ = result([1, 1], [(0, 1000, None, None, -1000, None), (1, 10, None, None, None, 10)])
check("6 Zinsen ohne Transaktionswert zählen einmal, nicht doppelt", near(r, 10 / 1010) and near(y["annual_yield_price"], 0))

r, *_ = result([100, 110], [(0, 0.001, None, None, -0.1, None), (1, 10, None, None, -1100, None)])
check("7 Restbestand unter 0,50 Euro erzeugt keine Scheinrendite", abs(r) < 1e-4)
r, *_ = result([100, 110, 110], [(0, 1, None, None, -100, None), (1, 100, None, None, -10890, None)])
check("8 günstiger Ausführungskurs zählt auf das eingesetzte Kapital", near(r, 0.1 + 110 / 10990))

cm = [(0, 1000, None, None, None, None), (1, 1000, None, None, None, None), (2, -2000, None, None, None, None),
      (3, 30, None, None, None, 30), (3, -6, None, -6, None, None)]
r, n, y, e = result([1, 1, 1, 1], cm, "cm")
check("9 Tagesgeld: Nettozins / Durchschnitt der Tage mit Guthaben", near(r, 24 / ((1000 + 2000 + 24) / 3)) and n == 3)
check("10 Tagesgeld in allen Jahresberichten ersetzt, keine Kursrendite", near(y["annual_yield_total"], r)
      and y["annual_yield_price"] == 0 and e == 0)

print(f"\n{ok}/{ok + fail} Tests bestanden")
sys.exit(1 if fail else 0)
