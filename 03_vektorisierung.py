### Vergleicht Bag-of-Words und TF-IDF für die Rostocker Problem-Meldungen. ###

from pathlib import Path

import numpy as np
import pandas as pd
from scipy.sparse import save_npz
from sklearn.feature_extraction.text import CountVectorizer, TfidfTransformer


## 1. Für beide Verfahren die bereinigten Texte laden.
ergebnisse = Path(__file__).resolve().parent / "ergebnisse"
daten = pd.read_excel(
    ergebnisse / "02_textvergleich.xlsx",
    sheet_name="Alle_Texte",
    usecols=["nummer", "Variante B"],
    dtype={"nummer": str, "Variante B": str},
    keep_default_na=False,
)

## 2. Bag-of-Words: Jede Zeile ist eine Meldung, jede Spalte ein Wort.
# str.split übernimmt die Wortgrenzen aus Schritt 02. Jede Zelle zählt,
# wie oft das jeweilige Wort in der jeweiligen Meldung vorkommt.
zaehler = CountVectorizer(analyzer=str.split)
bow = zaehler.fit_transform(daten["Variante B"])

## 3. TF-IDF: Dieselben Wortanzahlen nach ihrer Verbreitung im Bestand
## gewichten und jeden Meldungsvektor auf die Länge 1 normieren.
tfidf = TfidfTransformer(norm="l2").fit_transform(bow)

## 4. An einer Meldung vergleichen, wie sich die Wortgewichte unterscheiden.
treffer = daten.index[daten["nummer"] == "121475"]
zeile = treffer[0] if len(treffer) else 0
nummer = daten.at[zeile, "nummer"]

# Für jedes Wort die Zahl der Meldungen zählen, in denen es vorkommt.
wortschatz = pd.DataFrame({
    "Wort": zaehler.get_feature_names_out(),
    "Meldungen mit Wort": np.asarray((bow > 0).sum(axis=0)).ravel(),
})

# Nur die Beispielzeile als lesbare Tabelle darstellen.
beispiel = wortschatz.copy()
beispiel["Bag-of-Words"] = bow[zeile:zeile + 1].toarray().ravel()
beispiel["TF-IDF"] = tfidf[zeile:zeile + 1].toarray().ravel()
beispiel = beispiel.loc[beispiel["Bag-of-Words"] > 0]
beispiel = beispiel.sort_values(["TF-IDF", "Wort"], ascending=[False, True])

## 5. Beide Matrizen für die Themenanalyse speichern. Die Excel-Datei zeigt,
## welche Meldungsnummer zu welcher Zeile und welches Wort zu welcher Spalte gehört.
save_npz(ergebnisse / "03_bag_of_words.npz", bow)
save_npz(ergebnisse / "03_tfidf.npz", tfidf)
with pd.ExcelWriter(ergebnisse / "03_vektorvergleich.xlsx", engine="openpyxl") as excel:
    beispiel.round(4).to_excel(excel, sheet_name=f"Meldung_{nummer}", index=False)
    daten[["nummer"]].to_excel(excel, sheet_name="Meldungen", index_label="Matrixzeile")
    wortschatz.to_excel(excel, sheet_name="Wortschatz", index_label="Matrixspalte")

print("Meldungen:", bow.shape[0])
print("Unterschiedliche Wörter:", bow.shape[1])
print("Wortvorkommen insgesamt:", bow.sum())
print(f"Beispiel {nummer}:", daten.at[zeile, "Variante B"])
print(beispiel.round(4).to_string(index=False))