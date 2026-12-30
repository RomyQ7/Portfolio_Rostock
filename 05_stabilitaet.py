### Prüft, wie stabil die Themen aus Schritt 04b auf drei Teilstichproben sind. ###

from pathlib import Path

import numpy as np
import pandas as pd
from scipy.optimize import linear_sum_assignment
from scipy.sparse import load_npz
from sklearn.decomposition import LatentDirichletAllocation, NMF
from sklearn.feature_extraction.text import TfidfTransformer


ordner = Path(__file__).resolve().parent / "ergebnisse"
kandidaten = {"LDA": [11, 12], "NMF": [10, 14]}
startwerte = [11, 22, 33]  # Steuern die Auswahl der Meldungen.

## 1. Wortanzahlen, Spaltennamen und Themen aus dem vollständigen Datenbestand.
bow = load_npz(ordner / "03_bag_of_words.npz").tocsr()
spalten = pd.read_excel(
    ordner / "03_vektorvergleich.xlsx", sheet_name="Wortschatz",
    dtype={"Wort": str}, keep_default_na=False,
)
woerter = spalten.sort_values("Matrixspalte")["Wort"].to_numpy()
referenz = pd.read_excel(ordner / "04b_themenvergleich.xlsx", sheet_name="Themen")


def jaccard(liste_a, liste_b):
    """Anteil gemeinsamer Wörter an allen verschiedenen Wörtern beider Listen."""
    a, b = set(liste_a), set(liste_b)
    return len(a & b) / len(a | b)


paare = []
umfang = round(0.90 * bow.shape[0])
for start in startwerte:
    ## 2. Jede der vier Varianten erhält in diesem Lauf dieselben Meldungen.
    zufall = np.random.default_rng(start)
    zeilen = zufall.choice(bow.shape[0], size=umfang, replace=False)
    teil_bow = bow[np.sort(zeilen)]
    teil_tfidf = TfidfTransformer(norm="l2").fit_transform(teil_bow)

    for verfahren, themenzahlen in kandidaten.items():
        for k in themenzahlen:
            print(f"Stichprobe {start}: {verfahren} mit {k} Themen ...", flush=True)

            ## 3a. LDA verwendet die Wortanzahlen der Stichprobe.
            if verfahren == "LDA":
                modell = LatentDirichletAllocation(
                    n_components=k, learning_method="batch", max_iter=20, random_state=42
                )
                modell.fit(teil_bow)
            ## 3b. NMF verwendet die für diese Stichprobe neu berechneten TF-IDF-Werte.
            else:
                modell = NMF(n_components=k, init="nndsvda", max_iter=700, random_state=42)
                modell.fit(teil_tfidf)

            ## 4. Für jedes Thema die acht wichtigsten Wörter ermitteln.
            probe = []
            for gewichte in modell.components_:
                top = np.argsort(-gewichte, kind="stable")[:8]
                probe.append(woerter[top].tolist())
            basis = referenz[(referenz["Verfahren"] == verfahren) & (referenz["k"] == k)]
            basis = basis.sort_values("Thema")
            if len(basis) != k:
                raise ValueError(f"Bitte Schritt 04b mit {verfahren} und k={k} ausführen.")
            gesamt = basis["Top-Wörter"].str.split(", ").tolist()

            ## 5. Themennummern können wechseln. Jedes Thema bekommt ein Gegenstück.
            # Die Zuordnung maximiert die Summe der Jaccard-Werte über alle Themen.
            vergleich = np.array([[jaccard(a, b) for b in probe] for a in gesamt])
            links, rechts = linear_sum_assignment(vergleich, maximize=True)
            for i, j in zip(links, rechts):
                paare.append({
                    "Verfahren": verfahren, "k": k, "Startwert": start,
                    "Thema gesamt": int(basis.iloc[i]["Thema"]), "Thema Probe": int(j + 1),
                    "Jaccard": vergleich[i, j], "Wörter gesamt": ", ".join(gesamt[i]),
                    "Wörter Probe": ", ".join(probe[j]),
                })

## 6. Erst über die Themen eines Laufs, dann über die drei Läufe mitteln.
details = pd.DataFrame(paare)
uebersicht = details.pivot_table(
    index=["Verfahren", "k"], columns="Startwert", values="Jaccard", aggfunc="mean"
)
uebersicht.columns = [f"Probe {s}" for s in uebersicht.columns]
uebersicht["Mittelwert"] = uebersicht.mean(axis=1)
uebersicht = uebersicht.reset_index()

ziel = ordner / "05_stabilitaet.xlsx"
with pd.ExcelWriter(ziel, engine="openpyxl") as excel:
    uebersicht.round(4).to_excel(excel, sheet_name="Übersicht", index=False)
    details.round(4).to_excel(excel, sheet_name="Themenpaare", index=False)
    blatt = excel.sheets["Themenpaare"]
    blatt.auto_filter.ref = blatt.dimensions
    blatt.freeze_panes = "C2"
    for spalte in ["G", "H"]:
        blatt.column_dimensions[spalte].width = 80

print("Meldungen je Stichprobe:", umfang)
print(uebersicht.round(4).to_string(index=False))
print("Gespeichert unter:", ziel)