from pathlib import Path

import numpy as np
import pandas as pd
from scipy.optimize import linear_sum_assignment
from sklearn.decomposition import LatentDirichletAllocation, NMF
from sklearn.feature_extraction.text import CountVectorizer, TfidfTransformer

## 1. Variante B aus Schritt 02 laden. Die Nummer verbindet später jeden Text
# mit seiner Zuordnung. Variante C entfernt ausschließlich das ganze Wort „zwei“.
projekt = Path(__file__).resolve().parent
ordner = projekt / "ergebnisse"
daten = pd.read_excel(ordner / "02_textvergleich.xlsx", sheet_name="Alle_Texte",
                      usecols=["nummer", "Variante B"], dtype=str, keep_default_na=False)
texte_b = daten.set_index("nummer", verify_integrity=True)["Variante B"]
texte_c = texte_b.map(lambda text: " ".join(w for w in text.split() if w != "zwei"))

# Beide Varianten erhalten dieselben Wortspalten und dieselbe Zeilenreihenfolge.
zaehler = CountVectorizer(analyzer=str.split)
bow_b = zaehler.fit_transform(texte_b)
bow_c = zaehler.transform(texte_c)
woerter = zaehler.get_feature_names_out()
print("Meldungen:", len(texte_b), "| verändert:", (texte_b != texte_c).sum(),
      "| entfernte Vorkommen:", int(bow_b.sum() - bow_c.sum()),
      "| leere Texte in C:", texte_c.eq("").sum())

## 2. Die Kohärenz der acht wichtigsten Wörter wie in Schritt 04b berechnen.
# Für beide Varianten werden gemeinsame Wortvorkommen in denselben Meldungen gezählt.
vorkommen = bow_b.sign().astype("int64").tocsc()
spaeter, frueher = np.tril_indices(8, k=-1)


def kohaerenz(top):
    ausschnitt = vorkommen[:, top]
    gemeinsam = (ausschnitt.T @ ausschnitt).toarray()
    return np.log((gemeinsam[spaeter, frueher] + 1) / gemeinsam[frueher, frueher]).mean()


## 3. Dieselben Modelle wie in Schritt 04b mit festem Startwert berechnen.
zuordnung = pd.DataFrame(index=texte_b.index)
themen = []

for variante, bow in [("B", bow_b), ("C", bow_c)]:
    aktiv = np.flatnonzero(np.asarray(bow.sum(axis=0)).ravel())

    for verfahren, k in [("LDA", 11), ("NMF", 10)]:
        print(f"Berechne {verfahren} mit Variante {variante} ...", flush=True)

        if verfahren == "LDA":
            # LDA erhält die Wortanzahlen.
            modell = LatentDirichletAllocation(n_components=k, learning_method="batch",
                                               max_iter=20, random_state=42)
            gewichte = modell.fit_transform(bow)
        else:
            # NMF erhält die für diese Variante neu berechneten TF-IDF-Werte.
            tfidf = TfidfTransformer(norm="l2").fit_transform(bow)
            modell = NMF(n_components=k, init="nndsvda", max_iter=700, random_state=42)
            gewichte = modell.fit_transform(tfidf) * modell.components_.sum(axis=1)

        # Jede Meldung zählt beim stärksten Thema. 0 kennzeichnet einen Gleichstand.
        maximum = gewichte.max(axis=1, keepdims=True)
        nummer = gewichte.argmax(axis=1) + 1
        gleichauf = np.isclose(gewichte, maximum, rtol=1e-9, atol=0)
        nummer[gleichauf.sum(axis=1) > 1] = 0
        zuordnung[f"{verfahren} {variante}"] = nummer

        for thema, wortgewichte in enumerate(modell.components_, start=1):
            top = aktiv[np.argsort(-wortgewichte[aktiv], kind="stable")[:8]]
            themen.append([verfahren, variante, thema, int((nummer == thema).sum()),
                           ", ".join(woerter[top]), kohaerenz(top)])

themen = pd.DataFrame(themen, columns=["Verfahren", "Variante", "Thema", "Meldungen",
                                      "Top-Wörter", "Kohärenz"])

## 4. Themennummern können wechseln. B- und C-Gruppen werden so gepaart, dass
# möglichst viele Meldungen in einem zusammengehörigen Themenpaar liegen.
vergleich = []

for verfahren in ["LDA", "NMF"]:
    b, c = zuordnung[f"{verfahren} B"], zuordnung[f"{verfahren} C"]
    gueltig = (b > 0) & (c > 0)
    kreuz = pd.crosstab(b[gueltig], c[gueltig]).to_numpy()
    links, rechts = linear_sum_assignment(kreuz, maximize=True)
    gleich = int(kreuz[links, rechts].sum())

    mittel = themen.loc[themen["Verfahren"] == verfahren].groupby("Variante")["Kohärenz"].mean()
    vergleich.append([verfahren, mittel["B"], mittel["C"], int(gueltig.sum()),
                      gleich, int(gueltig.sum()) - gleich])

vergleich = pd.DataFrame(vergleich, columns=["Verfahren", "Kohärenz B", "Kohärenz C",
                                            "Vergleichbare Meldungen", "Gleiche Zuordnung",
                                            "Umgruppiert"])

## 5. Die Gruppe des Schrottfahrrad-Beispiels 126208 vor und nach der Änderung lesen.
# Beide Gruppen vollständig einbeziehen, damit auch neu hinzugekommene Texte sichtbar sind.
original = pd.read_excel(projekt / "klarschiffhro-meldungen.xlsx", dtype={"nummer": str},
                         usecols=["nummer", "beschreibung"]).set_index("nummer", verify_integrity=True)

in_b = zuordnung["NMF B"].eq(zuordnung.at["126208", "NMF B"])
in_c = zuordnung["NMF C"].eq(zuordnung.at["126208", "NMF C"])
nmf_c = themen.query("Verfahren == 'NMF' and Variante == 'C'").set_index("Thema")

faelle = pd.DataFrame({"In Gruppe B": in_b, "In Gruppe C": in_c, "NMF-Thema C": zuordnung["NMF C"]})
faelle = faelle.loc[in_b | in_c].copy()
faelle["Top-Wörter C"] = faelle["NMF-Thema C"].map(nmf_c["Top-Wörter"])
faelle["Originaltext"] = original.loc[faelle.index, "beschreibung"]
faelle["Beispiel aus 04b"] = faelle.index.isin(["126208", "128379", "124529"])
faelle = faelle.sort_values("Beispiel aus 04b", ascending=False, kind="stable")

## 6. Neue Excel-Auswertung speichern. Zuordnungen bleiben über die Nummer auffindbar.
ziel = ordner / "07_zahlworttest.xlsx"

with pd.ExcelWriter(ziel, engine="openpyxl") as excel:
    for titel, tabelle, breiten in [
        ("Vergleich", vergleich.round(4), [15, 17, 17, 28, 23, 18]),
        ("NMF-Prüfgruppe", faelle.reset_index(), [14, 17, 17, 18, 84, 95, 22]),
        ("Themen", themen.round(4), [15, 13, 12, 16, 86, 15]),
        ("Zuordnungen", zuordnung.reset_index(), [14, 12, 12, 12, 12]),
    ]:
        tabelle.to_excel(excel, sheet_name=titel, index=False, freeze_panes=(1, 0))
        blatt = excel.sheets[titel]
        blatt.auto_filter.ref = blatt.dimensions
        for spalte, breite in zip("ABCDEFG", breiten):
            blatt.column_dimensions[spalte].width = breite

    for zelle in excel.sheets["NMF-Prüfgruppe"]["F"][1:]:
        zelle.data_type = "s"

print(vergleich.round(4).to_string(index=False))
print("Gespeichert unter", ziel)