"""Offline-Tests der Übergabe an den Morgenbrief (MB-14) - ohne Netz, ohne echte Dateien."""
import json
import sys
import tempfile
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import morgenbrief_export as m  # noqa: E402

ok = fail = 0


def check(name, cond):
    global ok, fail
    ok, fail = ok + bool(cond), fail + (not cond)
    print(("OK   " if cond else "FAIL ") + name)


T = pd.Timestamp
GROUPS = {"etf": m.WERTPAPIERE, "akt": m.WERTPAPIERE, "alt": m.WERTPAPIERE, "cash": m.LIQUIDE, "guz": m.DC}
TICKERS = {"etf": "etf.de", "akt": "akt.de", "alt": "alt.de"}


def scenario(bookings, last_real="2026-12-29", end="2026-12-30", gaps=(), income=()):
    """Kurse: etf 100 -> 110 ab Dezember -> 111 am letzten Tag; akt 50; alt 20; cash/guz 1."""
    days = pd.date_range("2025-12-01", end)
    b = pd.DataFrame(bookings, columns=["date", "wkn", "bank", "delta", "tv"])
    b["date"] = pd.to_datetime(b["date"])
    p = pd.DataFrame({"etf": 100.0, "akt": 50.0, "alt": 20.0, "cash": 1.0, "guz": 1.0}, index=days)
    p.loc["2026-12-01":, "etf"] = 110.0
    p.loc[last_real:, "etf"] = 111.0
    shares = b.groupby(["date", "wkn"])["delta"].sum().unstack().reindex(days).fillna(0).cumsum()
    values = (shares * p[shares.columns]).stack().rename_axis(["date", "wkn"]).to_frame("value")
    real = p.copy()
    market = ["etf", "akt", "alt"]
    real.loc[[d for d in days if d.weekday() >= 5 or d > T(last_real)], market] = None
    for day, wkn in gaps:
        real.loc[day, wkn] = None
    prices = real.stack().dropna().rename_axis(["date", "wkn"]).to_frame("price")
    inc = pd.DataFrame(income, columns=["date", "wkn", "betrag"])
    inc["date"] = pd.to_datetime(inc["date"])
    return m.build_handover(values, prices, b, GROUPS, {}, TICKERS, inc)


BASE = [("2025-12-01", "etf", "a", 10, -1000), ("2025-12-01", "akt", "a", 10, -500), ("2025-12-01", "cash", "a", 500, None)]

r = scenario(BASE)
w = r["summen"]["wertpapiere"]
check("1a Stichtag = letzter Tag mit echten Kursen, nicht Kalendervortag", r["stichtag"] == "2026-12-29")
check("1b Vergleichstage", r["referenzen"] == {"vortag": "2026-12-28", "vormonat": "2026-11-30", "vorjahr": "2025-12-31"})
check("1c Vortag nur Kurs", w["vortag"] == {"wert_alt": 1600.0, "veraenderung": 10.0, "kaeufe": 0.0, "verkaeufe": 0.0, "kurseffekt": 10.0,
                                         "rendite": round(10 / 1600, 6)})
check("1d Cash eigene Gruppe, ohne Kurseffekt", r["summen"]["liquide"]["wert"] == 500 and "kurseffekt" not in r["summen"]["liquide"]["vortag"])
check("1e keine Warnungen", r["warnungen"] == [])

r = scenario(BASE + [("2026-12-10", "etf", "a", 2, -220), ("2026-12-11", "akt", "a", -4, 200)])
v = r["summen"]["wertpapiere"]["vormonat"]
check("2a Kauf und Verkauf getrennt", (v["kaeufe"], v["verkaeufe"]) == (220, 200))
check("2b Kurseffekt (10x11 + 2x1)", v["kurseffekt"] == 112)
check("2c Zerlegung geht auf", abs(v["veraenderung"] - (v["kaeufe"] - v["verkaeufe"] + v["kurseffekt"])) < 0.01)

r = scenario(BASE + [("2026-12-11", "akt", "a", -4, -200)])
v = r["summen"]["wertpapiere"]["vormonat"]
check("3a falsches Vorzeichen: trotzdem Verkauf", (v["kaeufe"], v["verkaeufe"]) == (0, 200))
check("3b falsches Vorzeichen: Warnung", len(r["warnungen"]) == 1 and "Vorzeichen" in r["warnungen"][0])

r = scenario(BASE + [("2026-12-11", "akt", "a", -4, None)])
check("4a fehlender Transaktionswert geschätzt", r["summen"]["wertpapiere"]["vormonat"]["verkaeufe"] == 200 and "geschätzt" in r["warnungen"][0])
r = scenario(BASE + [("2026-12-11", "akt", "a", -4, 2000)])
check("4b unplausibler Betrag gemeldet", any("passt nicht" in x for x in r["warnungen"]))

r = scenario(BASE + [("2026-12-11", "akt", "a", -4, 200), ("2026-12-11", "akt", "b", 4, -200)])
v = r["summen"]["wertpapiere"]["vormonat"]
check("5 Depotübertrag zählt nicht als Kauf/Verkauf", (v["kaeufe"], v["verkaeufe"]) == (0, 0))

r = scenario(BASE + [("2025-12-01", "alt", "a", 5, -100), ("2026-12-14", "alt", "a", -5, 100)])
a = [x for x in r["anlagen"] if x["wkn"] == "alt"]
check("6 ganz verkaufte Anlage bleibt sichtbar", len(a) == 1 and a[0]["wert"] == 0 and a[0]["vormonat"]["verkaeufe"] == 100)

r = scenario(BASE + [("2026-03-01", "guz", "a", 1000, 1000)])
check("7 Deferred Compensation nicht in Wertpapieren", r["summen"]["wertpapiere"]["vorjahr"]["kaeufe"] == 0
      and r["summen"][m.DC]["vorjahr"]["veraenderung"] == 1000 and r["warnungen"] == [])

r = scenario(BASE, gaps=[("2026-12-29", "akt")])
check("8 einzelner fehlender Kurs wird genannt", r["stichtag"] == "2026-12-29" and any("Kurs vom 28.12.2026" in x for x in r["warnungen"]))

r = scenario(BASE, last_real="2026-12-31", end="2027-01-01")
check("9 Jahreswechsel: Stichtag 31.12. vergleicht mit 31.12. davor", r["referenzen"]["vorjahr"] == "2025-12-31" and r["referenzen"]["vormonat"] == "2026-11-30")

# Rendite: etf 100 -> 110 (01.12.) -> 111 (29.12.)
ETF = [("2025-12-01", "etf", "a", 10, -1000)]
def twr(res, period="vormonat"):
    return res["summen"]["wertpapiere"][period]["rendite"]


check("11a TWR = Kursrendite ohne Umsatz", abs(twr(scenario(ETF)) - 0.11) < 1e-6)
check("11b Kauf ändert TWR nicht", abs(twr(scenario(ETF + [("2026-12-10", "etf", "a", 90, -9900)])) - 0.11) < 1e-6)
check("11c Teilverkauf ändert TWR nicht", abs(twr(scenario(ETF + [("2026-12-10", "etf", "a", -9, 990)])) - 0.11) < 1e-6)
check("11d Ausschüttung zählt mit", abs(twr(scenario(ETF, income=[("2026-12-29", "etf", 11.0)]), "vortag") - 21 / 1100) < 1e-6)
check("11e Komplettverkauf mit Verlust zählt", abs(twr(scenario(ETF + [("2026-12-10", "etf", "a", -10, 1045)] + BASE[1:2]))
      - ((1600 / 1500) * (1 - 55 / 1600) - 1)) < 1e-6)
r2 = scenario(ETF + [("2026-12-01", "etf", "a", 90, -9900)])
check("11g Kauf am Tag einer Kursbewegung verwässert nicht", abs(twr(r2) - 0.11) < 1e-6)
check("11f Liquide und DC ohne Rendite", "rendite" not in r["summen"]["liquide"]["vortag"] and "rendite" not in r["summen"][m.DC]["vortag"])

with tempfile.TemporaryDirectory() as tmp:
    target = Path(tmp) / "x.json"
    m.write_json(r, str(target))
    check("10 JSON lesbar, keine Zwischendatei", json.loads(target.read_text(encoding="utf-8")) == r and len(list(Path(tmp).iterdir())) == 1)

print(f"\n{ok}/{ok + fail} Tests bestanden")
sys.exit(1 if fail else 0)
