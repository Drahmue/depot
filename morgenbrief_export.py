"""
Übergabe an den Morgenbrief (MB-14): Wertveränderung gegen Vortag, Vormonat und Vorjahr
mit Käufen, Verkäufen und Kurseffekt, je Gruppe und je Anlage, als JSON-Datei.

Zerlegung:  Wert neu - Wert alt = Käufe - Verkäufe + Kurseffekt
Rendite:    zeitgewichtet (TWR) nur für Wertpapiere, mit Ausschüttungen, nach Gebühren und Steuern;
            Tagesrendite = Kursbewegung des Altbestands / Wert am Vortag
                           + übriger Tagesgewinn / (Wert am Vortag + Käufe des Tages)
Stichtag:   letzter Handelstag, für den mindestens die Hälfte der gehaltenen Anlagen mit Ticker
            einen echten Kurs hat (um 05:00 fehlt der Vortageskurs manchmal noch).
"""
import json
import os
from datetime import datetime, timedelta

import pandas as pd

LIQUIDE = "liquide"
DC = "deferred_compensation"
WERTPAPIERE = "wertpapiere"
KLASSE_ZU_GRUPPE = {"cash": LIQUIDE, "shadow bond": DC}   # alle anderen Klassen = Wertpapiere
MIN_KURSANTEIL = 0.5          # Anteil echter Kurse, ab dem ein Tag als Handelstag gilt
MAX_ABWEICHUNG = 0.05         # Transaktionswert gegen Stückzahl x Kurs
BAGATELLE = 100.0             # Beträge darunter erzeugen keine Warnung


def read_groups(filename: str) -> dict:
    """Liest je WKN die Gruppe (Wertpapiere, Liquide, Deferred Compensation) aus der Spalte 'Klasse'."""
    df = pd.read_excel(filename, usecols=["wkn", "Klasse"]).dropna(subset=["wkn"])
    return {str(w).lower(): KLASSE_ZU_GRUPPE.get(str(k).strip().lower(), WERTPAPIERE)
            for w, k in zip(df["wkn"], df["Klasse"])}


def read_bookings(filename: str) -> pd.DataFrame:
    """Liest die Einzelbuchungen (nicht je Tag zusammengefasst) mit date, wkn, bank, delta, tv."""
    df = pd.read_excel(filename, usecols=[0, 1, 2, 3, 7])
    df.columns = ["date", "wkn", "bank", "delta", "tv"]
    df = df.dropna(subset=["date", "wkn", "bank", "delta"])
    df["wkn"] = df["wkn"].astype(str).str.lower()
    df["bank"] = df["bank"].astype(str).str.lower()
    return df[df["delta"] != 0].reset_index(drop=True)


def read_income(filename: str) -> pd.DataFrame:
    """Liest je Buchung die Summe aus Gebühren, Steuern (beide negativ) und Zinsen/Dividenden."""
    df = pd.read_excel(filename, usecols=[0, 1, 5, 6, 8])
    df.columns = ["date", "wkn", "fees", "taxes", "interest_dividends"]
    df = df.dropna(subset=["date", "wkn"])
    df["wkn"] = df["wkn"].astype(str).str.lower()
    df["betrag"] = df[["fees", "taxes", "interest_dividends"]].fillna(0).sum(axis=1)
    return df.loc[df["betrag"] != 0, ["date", "wkn", "betrag"]].reset_index(drop=True)


def time_weighted_return(values: pd.DataFrame, prices: pd.DataFrame, trades: pd.DataFrame, income: pd.DataFrame,
                         start: pd.Timestamp, end: pd.Timestamp) -> float:
    """
    Zeitgewichtete Rendite im Zeitraum (start, end] als Produkt der Tagesrenditen minus 1.

    Käufe und Verkäufe verändern die Rendite nicht. Tage ohne Kapital zählen mit 0.
    values, prices: Tageswerte und aufgefüllte Kurse je WKN (alle Kalendertage); trades: date, kauf, verkauf; income: date, betrag.
    """
    days = pd.date_range(start, end)
    parts = values.reindex(days).fillna(0)
    value = parts.sum(axis=1)
    moves = prices.reindex(index=days, columns=parts.columns).pct_change(fill_method=None).fillna(0)
    hold = (parts.shift(1) * moves).sum(axis=1)      # Kursbewegung des Altbestands

    def per_day(df: pd.DataFrame, col: str) -> pd.Series:
        return df.groupby(pd.to_datetime(df["date"]).dt.normalize())[col].sum().reindex(days).fillna(0).astype(float)

    buy, sell = per_day(trades, "kauf"), per_day(trades, "verkauf")
    before = value.shift(1)
    gain = value - before - buy + sell + per_day(income, "betrag")
    capital = before + buy
    daily = (hold / before.where(before > 0)).fillna(0) + ((gain - hold) / capital.where(capital > 0)).fillna(0)
    daily = daily.iloc[1:]
    return float((1 + daily).prod() - 1)


def price_days(prices: pd.DataFrame, held: list) -> list:
    """Handelstage (Mo-Fr), an denen genügend gehaltene Anlagen einen echten Kurs haben."""
    if not held:
        return []
    table = prices["price"].dropna().unstack("wkn").reindex(columns=held)
    share = table.notna().mean(axis=1)
    return [d for d in share[share >= MIN_KURSANTEIL].index.sort_values() if d.weekday() < 5]


def reference_dates(days: list) -> dict:
    """Stichtag und Vergleichstage: voriger Handelstag, Ende Vormonat, 31.12. des Vorjahres."""
    if len(days) < 2:
        raise ValueError("Weniger als zwei Handelstage mit Kursen vorhanden")
    stichtag = days[-1]
    return {
        "stichtag": stichtag,
        "vortag": days[-2],
        "vormonat": stichtag.replace(day=1) - timedelta(days=1),
        "vorjahr": pd.Timestamp(stichtag.year - 1, 12, 31),
    }


def classify_bookings(bookings: pd.DataFrame, prices_ffill: pd.Series, groups: dict,
                      start: pd.Timestamp, end: pd.Timestamp) -> tuple:
    """
    Teilt Wertpapierbuchungen im Zeitraum (start, end] in Käufe und Verkäufe.

    Maßgeblich ist das Vorzeichen der Stückzahl, nicht das des Transaktionswerts. Fehlt der
    Transaktionswert, gilt Stückzahl x Kurs. Depotüberträge (gleiche WKN, gleicher Tag, Summe 0
    über mehrere Banken) zählen nicht.

    Rückgabe: (DataFrame mit date, wkn, kauf, verkauf; Liste mit Warnungen)
    """
    rows, warnings = [], []
    sel = bookings[(bookings["date"] > start) & (bookings["date"] <= end)
                   & (bookings["wkn"].map(groups).fillna(WERTPAPIERE) == WERTPAPIERE)]
    for (day, wkn), grp in sel.groupby(["date", "wkn"]):
        if grp["bank"].nunique() > 1 and abs(grp["delta"].sum()) < 1e-6 * grp["delta"].abs().sum():
            continue
        price = prices_ffill.get((day.normalize(), wkn))
        for row in grp.itertuples():
            estimate = abs(row.delta * price) if pd.notna(price) else None
            label = f"{wkn.upper()} {day:%d.%m.%Y}"
            if pd.notna(row.tv):
                amount = abs(row.tv)
                if row.tv * row.delta > 0:
                    warnings.append(f"Vorzeichen des Transaktionswerts falsch: {label}")
                if estimate is not None and abs(amount - estimate) > max(MAX_ABWEICHUNG * estimate, BAGATELLE):
                    warnings.append(f"Transaktionswert passt nicht zu Stückzahl x Kurs: {label}")
            elif estimate is not None:
                amount = estimate
                if amount > BAGATELLE:
                    warnings.append(f"Transaktionswert fehlt, mit Kurs geschätzt: {label}")
            else:
                warnings.append(f"Transaktionswert und Kurs fehlen: {label}")
                continue
            rows.append((day, wkn, amount if row.delta > 0 else 0.0, amount if row.delta < 0 else 0.0))
    return pd.DataFrame(rows, columns=["date", "wkn", "kauf", "verkauf"]), warnings


def build_handover(values_day: pd.DataFrame, prices: pd.DataFrame, bookings: pd.DataFrame,
                   groups: dict, names: dict, tickers: dict, income: pd.DataFrame, now: datetime = None) -> dict:
    """
    Berechnet die Übergabe.

    Parameter:
        values_day: MultiIndex (date, wkn), Spalte 'value' (über Banken summiert, Kurse aufgefüllt)
        prices: echte Kurse ohne Auffüllen, MultiIndex (date, wkn), Spalte 'price'
        bookings: Ergebnis von read_bookings
        groups, names, tickers: je WKN Gruppe, Name und Ticker (leer = kein Börsenkurs)
        income: Ergebnis von read_income
    """
    table = values_day["value"].unstack("wkn").sort_index()
    last = table.iloc[-1].fillna(0)
    held = [w for w in table.columns if tickers.get(w) and last[w] > 0]
    refs = reference_dates([d for d in price_days(prices, held) if d in table.index])
    stichtag = refs["stichtag"]
    periods = ("vortag", "vormonat", "vorjahr")

    days = pd.date_range(prices.index.get_level_values("date").min(), stichtag)
    real = prices["price"].dropna().unstack("wkn")
    filled = real.reindex(days).ffill()
    ffill = filled.stack()
    trades, warnings = classify_bookings(bookings, ffill, groups, min(refs[p] for p in periods), stichtag)

    for wkn in held:
        last_price = real[wkn].loc[:stichtag].last_valid_index() if wkn in real else None
        if last_price is None or last_price < stichtag:
            when = f"Kurs vom {last_price:%d.%m.%Y}" if last_price is not None else "kein Kurs"
            warnings.append(f"{names.get(wkn, wkn)}: {when}")

    new = table.loc[stichtag]
    if new.isna().any():
        missing = [w for w in table.columns if pd.isna(new[w]) and groups.get(w, WERTPAPIERE) == WERTPAPIERE
                   and bookings.loc[(bookings["wkn"] == w) & (bookings["date"] <= stichtag), "delta"].sum() > 1e-4]
        warnings += [f"Kein Wert am Stichtag: {w.upper()}" for w in missing]

    def change(wkns: list, group: str, period: str) -> dict:
        ref = refs[period]
        old = float(table.loc[ref, wkns].fillna(0).sum()) if ref in table.index else 0.0
        diff = float(new[wkns].fillna(0).sum()) - old
        result = {"wert_alt": round(old, 2), "veraenderung": round(diff, 2)}
        if group == WERTPAPIERE:
            t = trades[(trades["date"] > ref) & trades["wkn"].isin(wkns)]
            buy, sell = float(t["kauf"].sum()), float(t["verkauf"].sum())
            result.update(kaeufe=round(buy, 2), verkaeufe=round(sell, 2), kurseffekt=round(diff - buy + sell, 2))
            result["rendite"] = round(time_weighted_return(
                table[wkns], filled, trades[trades["wkn"].isin(wkns)],
                income[income["wkn"].isin(wkns)], ref, stichtag), 6)
        return result

    def block(wkns: list, group: str) -> dict:
        return {"wert": round(float(new[wkns].fillna(0).sum()), 2), **{p: change(wkns, group, p) for p in periods}}

    by_group = {g: [w for w in table.columns if groups.get(w, WERTPAPIERE) == g] for g in (WERTPAPIERE, LIQUIDE, DC)}
    anlagen = []
    for group, wkns in by_group.items():
        for wkn in wkns:
            data = block([wkn], group)
            active = data["wert"] or any(any(data[p].get(k) for k in ("wert_alt", "kaeufe", "verkaeufe")) for p in periods)
            if active:
                anlagen.append({"wkn": wkn, "name": names.get(wkn, wkn), "gruppe": group, **data})
    anlagen.sort(key=lambda a: -a["wert"])

    return {
        "version": 1,
        "erstellt": (now or datetime.now()).strftime("%Y-%m-%dT%H:%M:%S"),
        "stichtag": f"{stichtag:%Y-%m-%d}",
        "referenzen": {p: f"{refs[p]:%Y-%m-%d}" for p in periods},
        "warnungen": warnings,
        "summen": {g: block(w, g) for g, w in by_group.items()},
        "anlagen": anlagen,
    }


def write_json(data: dict, filename: str) -> None:
    """Schreibt über eine Zwischendatei, damit der Morgenbrief nie eine halbe Datei liest."""
    tmp = f"{filename}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2, allow_nan=False)
    os.replace(tmp, filename)


def export_morgenbrief(settings: dict, values_day_df: pd.DataFrame, instruments_df: pd.DataFrame, logger) -> bool:
    """
    Erstellt die Übergabedatei. Fehler werden geloggt, brechen den depot-Lauf aber nicht ab;
    der Morgenbrief erkennt eine nicht erneuerte Datei am Feld 'erstellt'.
    """
    export = (settings or {}).get("Export", {}).get("morgenbrief_to_json", {})
    if not export or not export.get("enabled", False):
        logger.info("Übergabe an den Morgenbrief ist deaktiviert.")
        return False
    try:
        files = settings["Files"]
        tickers = {w: t for w, t in instruments_df["ticker"].items() if pd.notna(t) and str(t).strip()}
        data = build_handover(
            values_day_df,
            pd.read_parquet(files["prices"]),      # echte Kurse; prices_df im Hauptprogramm ist aufgefüllt
            read_bookings(files["bookings"]),
            read_groups(files["instruments"]),
            instruments_df["instrument_name"].to_dict(),
            tickers,
            read_income(files["bookings"]),
        )
        write_json(data, export["filename"])
        for text in data["warnungen"]:
            logger.warning(f"Übergabe Morgenbrief: {text}")
        logger.info(f"Übergabe an den Morgenbrief erstellt: '{export['filename']}' (Stichtag {data['stichtag']})")
        return True
    except Exception as e:
        logger.error(f"Übergabe an den Morgenbrief fehlgeschlagen: {type(e).__name__}: {e}")
        return False
