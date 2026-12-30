from pathlib import Path

import pandas as pd

## 1. Ordner für die Excel-Ergebnisse und die öffentliche Auswertung festlegen.
projekt = Path(__file__).resolve().parent
quelle = projekt / "ergebnisse"
ziel = projekt / "github_ergebnisse"
ziel.mkdir(exist_ok=True)

## 2. Umfang der beiden Textvarianten für die Ergebnisdokumentation berechnen.
texte = pd.read_excel(
    quelle / "02_textvergleich.xlsx",
    sheet_name="Alle_Texte",
    usecols=["Variante A", "Variante B"],
    keep_default_na=False
)

zahlen = []
for variante in ["Variante A", "Variante B"]:
    wortanzahl = texte[variante].str.split().str.len()
    zahlen.append([
        variante,
        len(texte),
        int(wortanzahl.sum()),
        int(wortanzahl.eq(0).sum())
    ])

uebersicht = pd.DataFrame(zahlen, columns=[
    "Variante", "Meldungen", "Wortvorkommen", "Leere Texte"
])
uebersicht.to_csv(
    ziel / "02_textbereinigung.csv",
    index=False,
    encoding="utf-8-sig"
)

## 3. Ausgewählte Ergebnistabellen exportieren.

tabellen = [
    ("02_textvergleich.xlsx", "Top_15", "02_topwoerter.csv"),
    ("03_vektorvergleich.xlsx", "Meldung_121475", "03_vektorvergleich.csv"),
    ("04b_themenvergleich.xlsx", "Übersicht", "04_themenanzahlen.csv"),
    ("04b_themenvergleich.xlsx", "Themen", "04_modellthemen.csv"),
    ("05_stabilitaet.xlsx", "Übersicht", "05_stabilitaet.csv"),
    ("06_themenauswertung.xlsx", "Häufigkeiten", "06_haeufigkeiten.csv"),
    ("06_themenauswertung.xlsx", "Modellthemen", "06_arbeitsnamen.csv"),
    ("07_zahlworttest.xlsx", "Vergleich", "07_zahlworttest.csv"),
    ("07_zahlworttest.xlsx", "Themen", "07_themen_B_C.csv"),
    ("08_kategorienvergleich.xlsx", "NMF 2 im Vergleich", "08_nmf2_vergleich.csv"),
    ("08_kategorienvergleich.xlsx", "Hauptkategorien", "08_hauptkategorien.csv"),
    ("08_kategorienvergleich.xlsx", "Unterkategorien", "08_unterkategorien.csv"),
]

for datei, blatt, name in tabellen:
    tabelle = pd.read_excel(quelle / datei, sheet_name=blatt)

    if "Beobachtung" in tabelle.columns:
        tabelle = tabelle.drop(columns="Beobachtung")

    # Prozentangaben für CSV lesbar machen.
    if datei == "08_kategorienvergleich.xlsx":
        for spalte in tabelle.columns:
            if spalte.startswith("Anteil"):
                tabelle[spalte] = (tabelle[spalte] * 100).round(2)
                tabelle = tabelle.rename(columns={spalte: spalte + " (%)"})

    tabelle.to_csv(
        ziel / name,
        index=False,
        encoding="utf-8-sig"
    )

print("Ergebnistabellen gespeichert unter", ziel)