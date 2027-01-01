"""Offline-Tests des Tabellenstils der Excel-Exporte - ohne Netz, nur temporäre Dateien."""
import sys
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import depot  # noqa: E402

ok = fail = 0


def check(name, cond):
    global ok, fail
    ok, fail = ok + bool(cond), fail + (not cond)
    print(("OK   " if cond else "FAIL ") + name)


class Log:
    def __init__(self): self.warnings, self.errors = [], []
    def info(self, *_a): pass
    def warning(self, text): self.warnings.append(text)
    def error(self, text): self.errors.append(text)


def styles(general=None, own=None):
    export = {"a": {"enabled": True}, "b": {"enabled": True}}
    if general is not None:
        export["table_style"] = general
    if own is not None:
        export["b"]["table_style"] = own
    log = Log()
    depot.table_styles_apply({"Export": export}, log)
    return export["a"]["table_style"], export["b"]["table_style"], len(log.warnings)


L1, M2 = "TableStyleLight1", "TableStyleMedium2"
check("1 allgemeiner Stil gilt für alle Exporte", styles(M2) == (M2, M2, 0))
check("2 eigener Stil eines Exports hat Vorrang", styles(L1, M2) == (L1, M2, 0))
check("3 fehlender Eintrag: Standard mit Warnung", styles() == (L1, L1, 1))
check("4 ungültiger Eintrag: Standard mit Warnung", styles("TableStyleLight99") == (L1, L1, 1))
check("5 ungültiger eigener Stil: allgemeiner Stil mit Warnung", styles(M2, "blau") == (M2, M2, 1))
check("6 Groß-/Kleinschreibung egal", styles("tablestylemedium2") == (M2, M2, 0))

with tempfile.TemporaryDirectory() as tmp:
    file, log = str(Path(tmp) / "t.xlsx"), Log()
    index = pd.MultiIndex.from_product([pd.date_range("2026-03-02", periods=2), ["x", "y"]], names=["date", "wkn"])
    df = pd.DataFrame({"v": [1.0, 2.0, 3.0, 4.0]}, index=index)
    export = {"enabled": True, "filename": file, "column_formats": ["DD.MM.YY", "0.00"], "column_widths": [10, 12],
              "table_style": M2}
    depot.export_2D_df_to_excel_format(df, export, log)
    wb = load_workbook(file)
    ws = wb.active
    table = ws.tables["Table1"]
    check("7 Datei hat den Stil, den Bereich und den fixierten Kopf",
          table.tableStyleInfo.name == M2 and table.ref == "A1:C3" and ws.freeze_panes == "A2")
    check("8 Kopfzellen haben die Standardschrift, der Stil bestimmt die Farbe",
          all(c._style.fontId == 0 and c.fill.fill_type is None for c in ws[1]))
    check("9 Werte und Zahlenformate unverändert",
          [c.value for c in ws[3]][1:] == [3, 4] and ws["B2"].number_format == "0.00" and not log.errors)
    wb.close()
    check("10 Datei mit vorhandener Tabelle bleibt, Fehler im Log",
          depot.format_as_table(export, log) is False and len(log.errors) == 1)

print(f"\n{ok}/{ok + fail} Tests bestanden")
sys.exit(1 if fail else 0)
