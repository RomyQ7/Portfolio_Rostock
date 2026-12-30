from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment

## 1. Bereits berechnete Ergebnisse laden: LDA mit 11, NMF mit 10 Themen.
ordner = Path(__file__).resolve().parent / "ergebnisse"
quelle = ordner / "04b_themenvergleich.xlsx"
ziel = ordner / "06_themenauswertung.xlsx"
modelle = {"LDA": 11, "NMF": 10}


def lade_auswahl(blatt):
    daten = pd.read_excel(quelle, sheet_name=blatt, dtype={"Nummer": str})
    return daten.loc[daten["k"].eq(daten["Verfahren"].map(modelle))].copy()


## 2. Vorläufige Arbeitsnamen für diesen Modelllauf. 
offen = "Gemischt / weiter prüfen"
licht = "Öffentliche Beleuchtung"
abfall = "Abgelagerte Möbel und Abfälle"
befunde = [
    # LDA erklärt die Wortanzahlen (Bag-of-Words).
    ("LDA", 1, offen, "Straßenquerung, abgestellter Tisch und Auto ohne Kennzeichen"),
    ("LDA", 2, offen, "Schulweg, abgelegter Teppich und Baustellenumleitung"),
    ("LDA", 3, "Gefahren und Hindernisse auf Gehwegen", "Schadhafte Zufahrt, zugeparkter Bordstein und parkende Roller"),
    ("LDA", 4, offen, "Wegschaden, Schrankbrett und defekte Laterne"),
    ("LDA", 5, offen, "Masten auf einem Weg, Müll in einer Hecke und Farbe auf dem Gehweg"),
    ("LDA", 6, offen, "Fußgängerüberweg, Bewuchs am Parkplatz und Kabelbinder in Augenhöhe"),
    ("LDA", 7, offen, "Wildschweine am Weg, Kleinteile und Bauschutt"),
    ("LDA", 8, offen, "Verkehrsführung, Wildkräuter und verstopfte Regenrinne"),
    ("LDA", 9, offen, "Zwei Ablagerungen sowie eine Beschwerde über Reinigung und Parken"),
    ("LDA", 10, offen, "Sicht an Ausfahrten, Elektroschrott und Roller auf dem Gehweg"),
    ("LDA", 11, offen, "Fehlende Bordabsenkung, flackernde Laterne und Konflikte auf einem Gehweg"),

    # NMF verwendet die mit TF-IDF gewichteten Wörter.
    ("NMF", 1, licht, "Alle drei Meldungen betreffen eine Laterne"),
    ("NMF", 2, offen, "Vollsperrung, gefährlicher Schulweg und Brandruine"),
    ("NMF", 3, licht, "Alle drei Meldungen beschreiben ausgefallene oder flackernde Beleuchtung"),
    ("NMF", 4, abfall, "Zwei Meldungen zu abgestellten Holzschränken und eine zu Sofas"),
    ("NMF", 5, offen, "Schrottfahrrad, zwei defekte Laternen und zwei zerlegte Motorroller"),
    ("NMF", 6, "Hängengebliebene Wahlplakate", "Alle drei Texte melden verbliebene Wahlplakate"),
    ("NMF", 7, offen, "Unbenannter Gegenstand, abgestelltes Fahrrad und beschmiertes „Kranichpaar“"),
    ("NMF", 8, abfall, "Schrankbretter und Holzbretter im öffentlichen Raum"),
    ("NMF", 9, abfall, "Sperrmüllhaufen, Teppich mit Müll und abgelegtes Holzbrett"),
    ("NMF", 10, offen, "Zwei Meldungen zu Straßenlaternen und eine zu einem defekten Geländer"),
]
namen = pd.DataFrame(befunde, columns=["Verfahren", "Thema", "Arbeitsname", "Beobachtung"])

## 3. Arbeitsnamen mit den Themen und den zugehörigen Originalmeldungen verbinden.
schluessel = ["Verfahren", "Thema"]  # Pro Verfahren ist genau ein k ausgewählt.
themen = lade_auswahl("Themen").merge(namen, on=schluessel, how="left", validate="one_to_one")
if len(themen) != sum(modelle.values()) or themen["Arbeitsname"].isna().any():
    raise ValueError("Prüfe die ausgewählten Modelle und Themennummern aus Schritt 04b.")
beispiele = lade_auswahl("Beispiele").merge(
    namen[schluessel + ["Arbeitsname"]], on=schluessel, how="left", validate="many_to_one"
)

## 4. Gruppen mit gleichem Arbeitsnamen innerhalb jedes Verfahrens zusammenzählen.
summen = themen.groupby(["Verfahren", "Arbeitsname"], as_index=False)["Meldungen"].sum()
ohne = lade_auswahl("Übersicht")[["Verfahren", "Ohne eindeutige Zuordnung"]]
ohne = ohne.rename(columns={"Ohne eindeutige Zuordnung": "Meldungen"})
ohne = ohne.loc[ohne["Meldungen"] > 0].assign(Arbeitsname="Ohne Modellzuordnung")
summen = pd.concat([summen, ohne], ignore_index=True)
gesamt = summen.groupby("Verfahren")["Meldungen"].transform("sum")
summen["Anteil (%)"] = (100 * summen["Meldungen"] / gesamt).round(2)
summen = summen.sort_values(["Verfahren", "Meldungen"], ascending=[True, False])

## 5. Drei filterbare Excel-Blätter schreiben. Originaltexte als Text speichern.
themen = themen[["Verfahren", "k", "Thema", "Arbeitsname", "Meldungen", "Top-Wörter", "Beobachtung"]]
beispiele = beispiele[["Verfahren", "Thema", "Arbeitsname", "Auswahl", "Nummer", "Originaltext"]]
with pd.ExcelWriter(ziel, engine="openpyxl") as excel:
    for titel, tabelle, breiten in [
        ("Häufigkeiten", summen, [14, 42, 16, 16]),
        ("Modellthemen", themen, [14, 8, 10, 42, 16, 80, 90]),
        ("Beispiele", beispiele, [14, 10, 42, 25, 16, 100]),
    ]:
        tabelle.to_excel(excel, sheet_name=titel, index=False, freeze_panes=(1, 0))
        blatt = excel.sheets[titel]
        blatt.auto_filter.ref = blatt.dimensions
        for spalte, breite in zip("ABCDEFG", breiten):
            blatt.column_dimensions[spalte].width = breite
    for zelle in excel.sheets["Beispiele"]["F"][1:]:
        zelle.data_type = "s"
        zelle.alignment = Alignment(wrap_text=True, vertical="top")

print(summen.to_string(index=False))
print("Gespeichert unter", ziel)