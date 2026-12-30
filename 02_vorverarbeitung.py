### Vergleichen von zwei Varianten A und B der Textbereinigung für Klarschiff.HRO ###

from collections import Counter
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment


# Liste mit typischen Stoppwörtern für Variante B. Verneinungen wie „nicht“ und „ohne“ bleiben erhalten, da ggf. erforderlich für Bedeutung.
STOPPWOERTER = set("""
    aber als am an auch auf aus bei bis da das dass dem den der des die
    diese diesem diesen dieser dieses doch durch ein eine einem einen einer eines
    er es für hat haben hier ich im in ist man mit oder sich sie sind so um
    und vom von war waren was weil wenn werden wie wir wird wurde wurden zu zum zur
""".split())

# Grundlagen- Muster für A und B. Umlaute und Bindestrichwörter bleiben erhalten. Ein Punkt trennt Wörter.
WORTMUSTER = r"[^\W_]+(?:[-‑][^\W_]+)*"


def entferne_stoppwoerter(woerter):
    """Erzeugt für Variante B eine neue Wortliste aus den Wörtern von A."""
    return [wort for wort in woerter if wort not in STOPPWOERTER]


def haeufigste_woerter(wortlisten, variante):
    """Zählt für eine Variante die 15 häufigsten Wörter im gesamten Bestand."""
    zaehler = Counter()
    for woerter in wortlisten:
        # Jedes Vorkommen zählt, auch Wiederholungen innerhalb einer Meldung.
        zaehler.update(woerter)
    spalten = [f"Wort {variante}", f"Anzahl {variante}"]
    return pd.DataFrame(zaehler.most_common(15), columns=spalten)


## 1. Gemeinsame Datenauswahl für A und B

projekt = Path(__file__).resolve().parent
daten = pd.read_excel(
    projekt / "klarschiffhro-meldungen.xlsx",
    usecols=["nummer", "typ", "beschreibung"],
)

# Typ „Problem“ auswählen, fehlende Texte als "" behandeln und Leerzeichen am Anfang und Ende der Beschreibung entfernen.#
probleme = daten.loc[daten["typ"] == "Problem", ["nummer", "beschreibung"]].copy()
probleme["beschreibung"] = probleme["beschreibung"].fillna("").str.strip()

# Das Zeichen ~ kehrt die Auswahl um. Alle Beschreibungen außer leeren Einträgen und solchen, die nur aus einem Punkt bestehen, bleiben erhalten.
mit_text = ~probleme["beschreibung"].isin(["", "."])
auswahl = probleme.loc[mit_text].sort_values("nummer").copy()


## 2. Variante A – Kleinbuchstaben und Zerlegung in Wörter

# lower() schreibt den Text klein. findall() liefert pro Meldung die Wörter als Liste. 
woerter_a = auswahl["beschreibung"].str.lower().str.findall(WORTMUSTER)

# Verbinden der Wörter zu einem lesbaren Text.
auswahl["Variante A"] = woerter_a.str.join(" ")


## 3. Variante B – dieselben Wörter mit zusätzlichem Stoppwortfilter

# map() wendet den Filter auf die Wortliste jeder Meldung aus Variante A an.
woerter_b = woerter_a.map(entferne_stoppwoerter)
auswahl["Variante B"] = woerter_b.str.join(" ")


## 4. Beide Varianten vergleichen

# Zum Lesen > bis zu 20 Meldungen mit Original, A und B aus.
# Der feste Startwert 42 ergibt beim selben Datenstand dieselbe Stichprobe.
stichprobe = auswahl.sample(
    n=min(20, len(auswahl)), random_state=42
).sort_values("nummer")
stichprobe = stichprobe.rename(columns={"beschreibung": "Original"})

# Für die Ranglisten vwerden alle Meldungen verwendet. Zählen der Wörter
# je Variante getrennt und anschließend Nebeneinanderstellen der beiden Ranglisten.
top_a = haeufigste_woerter(woerter_a, "A")
top_b = haeufigste_woerter(woerter_b, "B")
rangliste = pd.concat([top_a, top_b], axis=1)


## 5. Ergebnisse in Excel speichern

ziel = projekt / "ergebnisse" / "02_textvergleich.xlsx"
ziel.parent.mkdir(exist_ok=True)

with pd.ExcelWriter(ziel, engine="openpyxl") as excel:
    # „Stichprobe“ dient der inhaltlichen Prüfung einzelner Meldungen.
    stichprobe.to_excel(excel, sheet_name="Stichprobe", index=False)

    # „Top_15“ zeigt, welche Wörter in jeder Variante am häufigsten vorkommen.
    rangliste.to_excel(excel, sheet_name="Top_15", index=False)

    # „Alle_Texte“ enthält beide Varianten für die spätere Vektorisierung.
    arbeitstexte = auswahl[["nummer", "Variante A", "Variante B"]]
    arbeitstexte.to_excel(excel, sheet_name="Alle_Texte", index=False)

    # Für die Lesbarkeit in Excel: Überschriften und Nummer beim Scrollen
    # sichtbar halten, Textspalten verbreitern und lange Texte umbrechen.
    beispiele = excel.sheets["Stichprobe"]
    beispiele.freeze_panes = "B2"
    for spalte in ["B", "C", "D"]:
        beispiele.column_dimensions[spalte].width = 45
    for zeile in beispiele.iter_rows(min_row=2, min_col=2, max_col=4):
        for zelle in zeile:
            zelle.data_type = "s"
            zelle.alignment = Alignment(wrap_text=True, vertical="top")
    for spalte in ["A", "B", "C", "D"]:
        excel.sheets["Top_15"].column_dimensions[spalte].width = 16


## 6. Kontrollzahlen im Terminal ausgeben

# str.len() zählt die Wörter pro Meldung. sum() addiert diese Zahlen.
# eq(0) prüft, welche Meldungen nach der jeweiligen Verarbeitung leer sind.
print("Verglichene Meldungen:", len(auswahl))
print("Wortvorkommen in A:", woerter_a.str.len().sum())
print("Wortvorkommen in B:", woerter_b.str.len().sum())
print("Meldungen ohne Wörter in A:", woerter_a.str.len().eq(0).sum())
print("Meldungen ohne Wörter in B:", woerter_b.str.len().eq(0).sum())
print("Excel-Vergleich gespeichert unter:", ziel)