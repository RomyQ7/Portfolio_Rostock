### Erster Vergleich möglicher Themenanzahlen für die Problemmeldungen. ###

from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
from scipy.sparse import load_npz
from sklearn.decomposition import LatentDirichletAllocation, NMF


THEMENZAHLEN = [4, 6, 8, 10, 11, 12, 13, 14]
STARTWERT = 42
ANZAHL_WOERTER = 8
projekt = Path(__file__).resolve().parent
ordner = projekt / "ergebnisse"


def kohaerenz(wortspalten, vorkommen):
    ## Mittlere UMass-Kohärenz der geordneten Top-Wörter ##
    # Die Diagonale zählt Dokumente mit einem Wort. Andere Zellen zählen Dokumente mit beiden Wörtern. #
    # Pro Wortpaar ist das höher gerankte Wort der Bezugspunkt. Die Addition von 1 glättet den Zähler.
    teil = vorkommen[:, wortspalten]
    gemeinsam = (teil.T @ teil).toarray()
    spaeter, frueher = np.tril_indices(len(wortspalten), k=-1)
    return np.log((gemeinsam[spaeter, frueher] + 1) / gemeinsam[frueher, frueher]).mean()


## 1. Matrizen aus Schritt 03 laden. Jede Matrixzeile hat eine Meldungsnummer
# und jede Matrixspalte ein Wort. Die Originaltexte dienen der späteren Prüfung.
bow = load_npz(ordner / "03_bag_of_words.npz")
tfidf = load_npz(ordner / "03_tfidf.npz")
achsen = ordner / "03_vektorvergleich.xlsx"
zeilen = pd.read_excel(achsen, sheet_name="Meldungen", dtype={"nummer": str})
spalten = pd.read_excel(achsen, sheet_name="Wortschatz", dtype={"Wort": str}, keep_default_na=False)
nummern = zeilen.sort_values("Matrixzeile")["nummer"].to_numpy()
woerter = spalten.sort_values("Matrixspalte")["Wort"].to_numpy()
if bow.shape != tfidf.shape or bow.shape != (len(nummern), len(woerter)):
    raise ValueError("Die Matrizen und Achsen aus Schritt 03 passen nicht zusammen.")

original = pd.read_excel(
    projekt / "klarschiffhro-meldungen.xlsx", usecols=["nummer", "beschreibung"],
    dtype={"nummer": str}, keep_default_na=False,
).set_index("nummer", verify_integrity=True)
meldungen = original.loc[nummern].reset_index()
vorkommen = bow.sign().astype("int64").tocsc()  # Ein Wort zählt höchstens 1x je Meldung.

uebersicht, themen, beispiele = [], [], []
for verfahren in ["LDA", "NMF"]:
    for k in THEMENZAHLEN:
        print(f"Berechne {verfahren} mit {k} Themen ...", flush=True)

        ## 2a. LDA lernt aus Wortanzahlen. Pro Meldung liefert es Themenanteile.
        if verfahren == "LDA":
            modell = LatentDirichletAllocation(
                n_components=k, learning_method="batch", max_iter=20, random_state=STARTWERT
            )
            gewichte = modell.fit_transform(bow)

        ## 2b. NMF zerlegt die TF-IDF-Matrix in Meldungs- und Wortgewichte.
        # Die Wortgewichtssumme macht den Beitrag jedes Themas zur rekonstruierten
        # Meldung unabhängig von der frei wählbaren Skalierung der beiden Faktoren.
        else:
            modell = NMF(n_components=k, init="nndsvda", max_iter=700, random_state=STARTWERT)
            gewichte = modell.fit_transform(tfidf) * modell.components_.sum(axis=1)

        ## 3. Jede Meldung zählt einmal beim stärksten Thema. Bei Gleichstand
        # (einschließlich nur Nullen) bleibt die Zuordnung offen.
        hoechste = gewichte.max(axis=1, keepdims=True)
        zuordnung = gewichte.argmax(axis=1)
        gleichauf = np.isclose(gewichte, hoechste, rtol=1e-9, atol=0)
        zuordnung[gleichauf.sum(axis=1) > 1] = -1

        werte = []
        for t, wortgewichte in enumerate(modell.components_):
            top = np.argsort(-wortgewichte, kind="stable")[:ANZAHL_WOERTER]
            wert = kohaerenz(top, vorkommen)
            werte.append(wert)
            gruppe = meldungen.loc[zuordnung == t].copy()
            thema = {"Verfahren": verfahren, "k": k, "Thema": t + 1}
            themen.append({
                **thema, "Top-Wörter": ", ".join(woerter[top]), "Kohärenz": wert,
                "Meldungen": len(gruppe), "Anteil (%)": 100 * len(gruppe) / len(meldungen),
            })

            ## 4. Je Thema bis zu drei verschiedene Originaltexte zum Lesen:
            # die stärkste Zuordnung und zwei zufällig gezogene weitere Fälle.
            gruppe["Gewicht"] = gewichte[zuordnung == t, t]
            gruppe = gruppe.sort_values("Gewicht", ascending=False, kind="stable")
            gruppe = gruppe.drop_duplicates("beschreibung")
            rest = gruppe.iloc[1:]
            weitere = rest.sample(n=min(2, len(rest)), random_state=STARTWERT)
            for art, auswahl in [("Stärkste Zuordnung", gruppe.head(1)), ("Stichprobe", weitere)]:
                for fall in auswahl.itertuples():
                    beispiele.append({**thema, "Auswahl": art, "Nummer": fall.nummer,
                                      "Originaltext": fall.beschreibung})

        uebersicht.append({"Verfahren": verfahren, "k": k,
                           "Mittlere Kohärenz": np.mean(werte),
                           "Ohne eindeutige Zuordnung": int((zuordnung == -1).sum())})

## 5. Drei filterbare Excel-Blätter für Kennzahlen, Themen und Originalbeispiele.
ziel = ordner / "04b_themenvergleich.xlsx"
with pd.ExcelWriter(ziel, engine="openpyxl") as excel:
    for name, daten, breiten in [
        ("Übersicht", uebersicht, [14, 8, 22, 32]),
        ("Themen", themen, [14, 8, 10, 90, 16, 16, 16]),
        ("Beispiele", beispiele, [14, 8, 10, 24, 14, 100]),
    ]:
        pd.DataFrame(daten).round(4).to_excel(excel, sheet_name=name, index=False)
        blatt = excel.sheets[name]
        blatt.freeze_panes = "C2"
        blatt.auto_filter.ref = blatt.dimensions
        for spalte, breite in enumerate(breiten, start=1):
            blatt.column_dimensions[get_column_letter(spalte)].width = breite
    for zelle in excel.sheets["Beispiele"]["F"][1:]:
        zelle.data_type = "s"
        zelle.alignment = Alignment(wrap_text=True, vertical="top")

print(pd.DataFrame(uebersicht).round(4).to_string(index=False))
print("Gespeichert unter:", ziel)