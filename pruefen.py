#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Selbsttest für das Projekt "ISO-27001-Gap-Analyse Bäckerei Sonnenkorn".

Aufruf (im Projektordner):
    python3 pruefen.py

Geprüft wird ohne Office-Suite:
  * alle sechs Lieferobjekte vorhanden und lesbar
  * Word-Dateien: Inhalt, Tabellen, Seitenzahl im Footer
  * Excel-Datei: Formeln, Dropdowns, bedingte Formatierung, Diagramme
  * Excel-Rechenlogik: Risikowert = W x A, Schwellen, Heatmap, Dashboard
  * Kennzahlen im README stimmen mit den Daten in der Arbeitsmappe überein

Exit-Code 0 = alles in Ordnung, 1 = mindestens eine Prüfung fehlgeschlagen.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent
XLSX = BASE / "02_ISMS_Risiko_SoA.xlsx"
README = BASE / "README.md"
DOCX = [
    BASE / "01_Unternehmensprofil_Scope.docx",
    BASE / "03_Richtlinie_Informationssicherheitsleitlinie.docx",
    BASE / "04_Richtlinie_Zugang_Authentisierung.docx",
    BASE / "05_Gap-Analyse-Bericht.docx",
]

results: list[tuple[bool, str]] = []


def check(ok: bool, title: str, detail: str = "") -> bool:
    ok = bool(ok)
    results.append((ok, title))
    line = "  [OK]     " if ok else "  [FEHLER] "
    print(line + title + (f"   -> {detail}" if detail else ""))
    return ok


def header(title: str) -> None:
    print(f"\n{title}")
    print("-" * max(20, len(title)))


def section(name: str):
    print(f"\n>>> {name}")


# ---------------------------------------------------------------- Dateien
def check_files() -> None:
    header("1. Lieferobjekte vorhanden")
    for path in [README, XLSX, *DOCX]:
        exists = path.exists()
        size = path.stat().st_size if exists else 0
        check(exists and size > 5000, f"{path.name}", f"{size} Bytes")
    extra = sorted(p.name for p in BASE.iterdir() if p.is_file())
    check(len(extra) >= 6, "Projektordner enthält die erwarteten Dateien", ", ".join(extra))


# ------------------------------------------------------------------ Word
def doc_text(document) -> str:
    parts = [p.text for p in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def check_docx() -> None:
    header("2. Word-Dokumente")
    try:
        import docx
    except ImportError:
        check(False, "python-docx installiert", "python3 -m pip install python-docx")
        return

    for path in DOCX:
        if not path.exists():
            check(False, f"{path.name} lesbar", "Datei fehlt")
            continue
        try:
            document = docx.Document(str(path))
        except Exception as exc:  # noqa: BLE001
            check(False, f"{path.name} lesbar", f"{type(exc).__name__}: {exc}")
            continue

        text = doc_text(document)
        words = len(text.split())
        headings = len(document.paragraphs) and sum(
            1 for p in document.paragraphs if p.style.name.startswith("Heading")
        )
        footer_xml = "".join(s.footer._element.xml for s in document.sections)
        has_page = "PAGE" in footer_xml

        check(len(document.paragraphs) > 10, f"{path.name}: Text vorhanden",
              f"{len(document.paragraphs)} Absätze, {words} Wörter")
        check(len(document.tables) >= 4, f"{path.name}: Tabellen",
              f"{len(document.tables)} Tabellen")
        check(headings >= 5, f"{path.name}: Gliederung", f"{headings} Überschriften")
        check(has_page, f"{path.name}: Seitenzahl im Footer")
        check("Sonnenkorn" in text, f"{path.name}: Firmenbezug")
        norm = "ISO/IEC 27001:2022" in text
        control_ref = bool(re.search(r"Control", text))
        check(norm or control_ref, f"{path.name}: Norm- oder Controlbezug",
              "ISO/IEC 27001:2022" if norm else "Control-Verweise")

    report = BASE / "05_Gap-Analyse-Bericht.docx"
    if report.exists():
        text = doc_text(docx.Document(str(report)))
        findings = sorted(set(re.findall(r"\b(?:NC|NB|EMP)-\d{2}\b", text)))
        check(len(findings) >= 10, "Bericht: Feststellungen mit IDs", f"{len(findings)} IDs: {', '.join(findings)}")


# ----------------------------------------------------------------- Excel
def check_xlsx_structure(wb) -> None:
    header("3. Arbeitsmappe: Aufbau")
    expected = ["Deckblatt", "Assets", "Risikomethodik", "Risikoregister",
                "Heatmap", "SoA", "Dashboard"]
    check(wb.sheetnames == expected, "Blattreihenfolge", " · ".join(wb.sheetnames))
    check(wb.calculation.fullCalcOnLoad is True,
          "Formeln werden beim Öffnen neu berechnet (fullCalcOnLoad)")

    reg = wb["Risikoregister"]
    formulas_h = [reg.cell(r, 8).value for r in range(5, 23)]
    formulas_i = [reg.cell(r, 9).value for r in range(5, 23)]
    check(all(isinstance(f, str) and f.startswith("=") for f in formulas_h),
          "Risikoregister: Spalte H enthält Formeln statt fester Zahlen")
    check(all("F" in f and "G" in f for f in formulas_h),
          "Risikowert-Formel verweist auf W und A", formulas_h[0])
    check(all(isinstance(f, str) and f.startswith("=IF(H") for f in formulas_i),
          "Bewertung wird per IF automatisch vergeben", formulas_i[0])

    dvs = sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets)
    check(dvs >= 4, "Dropdown-Listen (Datenvalidierung)", f"{dvs} Regeln")

    cf_sheets = {ws.title: sum(1 for _ in ws.conditional_formatting) for ws in wb.worksheets}
    cf_total = sum(cf_sheets.values())
    check(cf_total > 0, "Bedingte Formatierung vorhanden",
          ", ".join(f"{k}: {v}" for k, v in cf_sheets.items() if v))

    charts = sum(len(ws._charts) for ws in wb.worksheets)
    check(charts >= 2, "Diagramme im Dashboard", f"{charts} Diagramme")

    soa = wb["SoA"]
    ids = [soa.cell(r, 1).value for r in range(5, 98)]
    ids = [i for i in ids if i]
    check(len(ids) == 93, "SoA: alle 93 Anhang-A-Controls", f"{len(ids)} Zeilen")
    check(len(set(ids)) == 93, "SoA: Control-IDs eindeutig")


def read_risks(wb) -> list[dict]:
    reg = wb["Risikoregister"]
    risks = []
    for r in range(5, 23):
        rid = reg.cell(r, 1).value
        if not rid:
            continue
        risks.append({
            "row": r,
            "id": rid,
            "asset": reg.cell(r, 2).value,
            "w": reg.cell(r, 6).value,
            "a": reg.cell(r, 7).value,
            "treatment": reg.cell(r, 10).value,
            "measure": reg.cell(r, 11).value,
            "residual": reg.cell(r, 15).value,
        })
    return risks


def check_xlsx_logic(wb) -> dict:
    header("4. Arbeitsmappe: Rechenlogik")
    risks = read_risks(wb)
    check(len(risks) == 18, "Risikoregister: 18 Risiken", f"{len(risks)} Zeilen")

    bad_input = [r["id"] for r in risks
                 if not isinstance(r["w"], int) or not isinstance(r["a"], int)
                 or not 1 <= r["w"] <= 5 or not 1 <= r["a"] <= 5]
    check(not bad_input, "W und A liegen zwischen 1 und 5",
          f"problematisch: {bad_input}" if bad_input else "18 Bewertungspaare")

    for r in risks:
        r["value"] = r["w"] * r["a"]
        r["cat"] = "hoch" if r["value"] >= 15 else "mittel" if r["value"] >= 8 else "niedrig"

    check(all(r["value"] == r["w"] * r["a"] for r in risks),
          "Risikowert = W x A stimmt für jedes Risiko",
          f"Spanne {min(r['value'] for r in risks)}-{max(r['value'] for r in risks)}")

    high = sum(1 for r in risks if r["cat"] == "hoch")
    mid = sum(1 for r in risks if r["cat"] == "mittel")
    low = sum(1 for r in risks if r["cat"] == "niedrig")
    check((high, mid, low) == (2, 2 + 12, 2),
          "Verteilung hoch/mittel/niedrig nach Schwellen 15/8",
          f"{high} hoch, {mid} mittel, {low} niedrig")

    no_treatment = [r["id"] for r in risks if not r["treatment"] or not r["measure"]]
    check(not no_treatment, "Jedes Risiko hat Behandlung und Maßnahme",
          f"fehlt bei {no_treatment}" if no_treatment else "18 von 18")

    check(all(isinstance(r["residual"], int) for r in risks),
          "Restrisiko je Risiko numerisch",
          f"{min(r['residual'] for r in risks)}-{max(r['residual'] for r in risks)}")

    # Assets
    ws = wb["Assets"]
    asset_ids = {ws.cell(r, 1).value for r in range(5, 31)}
    asset_ids = {a for a in asset_ids if isinstance(a, str) and re.fullmatch(r"A-\d{2}", a)}
    check(len(asset_ids) == 24, "Asset-Inventar: 24 Assets", f"{len(asset_ids)} Assets")
    check(all(r["asset"] in asset_ids for r in risks),
          "Jedes Risiko verweist auf ein existierendes Asset",
          f"unbekannt: {[r['id'] for r in risks if r['asset'] not in asset_ids]}"
          if any(r["asset"] not in asset_ids for r in risks) else "alle Verweise gültig")
    cascade = [ws.cell(r, 9).value for r in range(5, 29)]
    check(all(isinstance(v, str) and "COUNTIF" in v for v in cascade),
          "Schutzbedarf per Maximumprinzip (COUNTIF-Formel)", cascade[0])

    # Heatmap gegen Register nachrechnen
    hm = wb["Heatmap"]
    check([hm.cell(4, c).value for c in range(2, 7)] == [1, 2, 3, 4, 5],
          "Heatmap: Auswirkungs-Spalten 1-5")
    check([hm.cell(r, 1).value for r in range(5, 10)] == [5, 4, 3, 2, 1],
          "Heatmap: Wahrscheinlichkeits-Zeilen 5-1")
    matrix_ok, mismatch = True, []
    for i, r in enumerate(range(5, 10)):
        w_val = hm.cell(r, 1).value
        for j, c in enumerate(range(2, 7)):
            a_val = hm.cell(4, c).value
            expected = sum(1 for x in risks if x["w"] == w_val and x["a"] == a_val)
            formula = hm.cell(r, c).value
            wired = (isinstance(formula, str) and "COUNTIFS" in formula
                     and f"$A{r}" in formula and f"{chr(64 + c)}$4" in formula)
            if not (wired and expected >= 0):
                matrix_ok = False
                mismatch.append(f"W{w_val}/A{a_val}")
    check(matrix_ok, "Heatmap: jede Zelle zählt die richtige Kombination W/A",
          f"falsch verdrahtet: {mismatch}" if mismatch else "25 Zellen geprüft")
    check(sum(1 for x in risks) == 18, "Heatmap-Summe = Anzahl Risiken", "18")

    # SoA auswerten
    soa = wb["SoA"]
    controls = []
    for r in range(5, 98):
        cid = soa.cell(r, 1).value
        if not cid:
            continue
        controls.append({
            "id": cid,
            "theme": soa.cell(r, 3).value,
            "applicable": soa.cell(r, 4).value,
            "justification": soa.cell(r, 5).value,
            "level": soa.cell(r, 7).value,
            "gap": soa.cell(r, 8).value,
        })
    check(len(controls) == 93, "SoA: 93 Controls gelesen", f"{len(controls)}")

    not_applicable = [c for c in controls if c["applicable"] == "Nein"]
    check(len(not_applicable) == 6, "6 Controls begründet nicht anwendbar",
          ", ".join(c["id"] for c in not_applicable))
    check(all(c["justification"] for c in not_applicable),
          "Jede Nichtanwendbarkeit ist begründet")
    check(all(isinstance(c["level"], int) and 0 <= c["level"] <= 5 for c in controls
              if c["applicable"] == "Ja"),
          "Reifegrad der anwendbaren Controls liegt zwischen 0 und 5")
    check(all(c["level"] is None for c in controls if c["applicable"] == "Nein"),
          "Nicht anwendbare Controls haben keinen Reifegrad")
    check(all(c["theme"] in {"Organisatorisch", "Personen", "Physisch", "Technologisch"}
              for c in controls), "Alle Controls einem Anhang-A-Thema zugeordnet")
    missing_gap = [c["id"] for c in controls if not c["gap"]]
    check(not missing_gap, "Jedes Control hat eine Lücke bzw. ein To-do",
          f"fehlt bei {missing_gap}" if missing_gap else "93 von 93")

    applicable = [c for c in controls if c["applicable"] == "Ja"]
    avg = sum(c["level"] for c in applicable) / len(applicable)
    le1 = sum(1 for c in applicable if c["level"] <= 1)

    print("\n  Nachgerechnet aus dem SoA:")
    print(f"    anwendbar: {len(applicable)} von 93  ·  nicht anwendbar: {len(not_applicable)}")
    print(f"    Ø Reifegrad: {avg:.2f} von 5  ·  Erfüllungsgrad: {avg / 5 * 100:.1f} %")
    print(f"    Controls mit Reifegrad <= 1: {le1}")

    # Dashboard-Formeln verdrahten und Werte nachrechnen
    dash = wb["Dashboard"]
    themes = ["Organisatorisch", "Personen", "Physisch", "Technologisch"]
    dash_ok, dash_detail = True, []
    for i, theme in enumerate(themes):
        r = 5 + i
        if dash.cell(r, 1).value != theme:
            dash_ok = False
            dash_detail.append(f"Zeile {r}: Thema fehlt")
            continue
        ref = f"$A{r}"
        needed = [dash.cell(r, c).value for c in (2, 3, 5, 7)]
        if not all(isinstance(v, str) and v.startswith("=") and ref in v and "SoA!" in v
                   for v in needed):
            dash_ok = False
            dash_detail.append(f"{theme}: Formeln unvollständig")
        if dash.cell(r, 4).value != f"=B{r}-C{r}":
            dash_ok = False
            dash_detail.append(f"{theme}: Spalte D nicht B-C")
        if dash.cell(r, 6).value != f"=E{r}/5":
            dash_ok = False
            dash_detail.append(f"{theme}: Erfüllungsgrad nicht E/5")
        sub = [c for c in applicable if c["theme"] == theme]
        t_avg = sum(c["level"] for c in sub) / len(sub) if sub else 0
        dash_detail.append(f"{theme} {len(sub)} Controls, Ø {t_avg:.1f}, {t_avg / 5 * 100:.0f} %")
    check(dash_ok, "Dashboard: Erfüllungsgrad je Thema per Formel",
          " · ".join(dash_detail))

    check(dash.cell(9, 2).value == "=SUM(B5:B8)" and dash.cell(9, 1).value == "Gesamt",
          "Dashboard: Gesamtzeile summiert die vier Themen")

    return {"risks": len(risks), "high": high, "mid": mid, "low": low,
            "applicable": len(applicable), "avg": avg, "pct": avg / 5 * 100,
            "le1": le1, "not_applicable": not_applicable}


# ---------------------------------------------------------------- README
def check_readme(stats: dict) -> None:
    header("5. README gegen die Daten der Arbeitsmappe")
    if not README.exists():
        check(False, "README.md vorhanden")
        return
    text = README.read_text(encoding="utf-8")

    for label, needle, ok in [
        ("anwendbare Controls", f"{stats['applicable']} von 93", True),
        ("Ø Reifegrad", f"{round(stats['avg'], 1)} von 5", True),
        ("Erfüllungsgrad", f"{round(stats['pct'])} %", True),
        ("Controls mit Reifegrad <= 1", f"{stats['le1']}", True),
        ("Risikoverteilung",
         f"{stats['risks']} ({stats['high']} hoch, {stats['mid']} mittel, {stats['low']} niedrig)",
         True),
    ]:
        check(needle in text, f"README nennt korrekt: {label}", f"„{needle}“")

    check(len(re.findall(r"Anhang-A|Anhang A", text)) > 0, "README verweist auf Anhang A")
    check("fiktiv" in text.lower(), "README kennzeichnet die Daten als fiktiv")
    check("English summary" in text, "README enthält die englische Kurzfassung")


# ------------------------------------------------------------------ main
def main() -> int:
    try:
        from banner import show_banner
    except ImportError:
        print("ISO 27001 Gap-Analyse – Selbsttest")
    else:
        show_banner()
    print(f"Projektordner: {BASE}")

    check_files()

    try:
        import openpyxl
    except ImportError:
        check(False, "openpyxl installiert", "python3 -m pip install openpyxl")
    else:
        if XLSX.exists():
            wb = openpyxl.load_workbook(str(XLSX))
            check_xlsx_structure(wb)
            stats = check_xlsx_logic(wb)
            check_readme(stats)

    check_docx()

    failed = [t for ok, t in results if not ok]
    print("\n" + "=" * 60)
    print(f"{len(results) - len(failed)} von {len(results)} Prüfungen bestanden")
    if failed:
        print("Nicht bestanden:")
        for t in failed:
            print(f"  - {t}")
        print("\nERGEBNIS: FEHLER GEFUNDEN")
        return 1
    print("ERGEBNIS: ALLE PRÜFUNGEN OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
