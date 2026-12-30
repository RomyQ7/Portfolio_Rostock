from pathlib import Path

import pandas as pd

## 1. Die fertigen Themenzuordnungen der Hauptvariante B laden.
# LDA B hat 11 Themen, NMF B hat 10 Themen. 0 steht für Gleichstand.
projekt = Path(__file__).resolve().parent
ordner = projekt / "ergebnisse"
modelle = ["LDA B", "NMF B"]

zuordnung = pd.read_excel(
    ordner / "07_zahlworttest.xlsx",
    sheet_name="Zuordnungen",
    usecols=["nummer", *modelle],
    dtype={"nummer": "string"},
)

## 2. Die städtischen Kategorien über die Meldungsnummer ergänzen.
stadt = pd.read_excel(
    projekt / "klarschiffhro-meldungen.xlsx",
    usecols=["nummer", "hauptkategorie", "unterkategorie"],
    dtype="string",
    keep_default_na=False,
).rename(columns={
    "hauptkategorie": "Hauptkategorie",
    "unterkategorie": "Unterkategorie",
})

for tabelle in [zuordnung, stadt]:
    tabelle["nummer"] = tabelle["nummer"].str.strip()
    if tabelle["nummer"].fillna("").eq("").any():
        raise ValueError("In einer Eingabedatei fehlt eine Meldungsnummer.")

# Modellzuordnung soll genau eine passende Zeile in der Stadtdatei haben.
daten = zuordnung.merge(
    stadt, on="nummer", how="left", validate="one_to_one", indicator=True
)
fehlen = daten.loc[daten["_merge"] != "both", "nummer"]
if not fehlen.empty:
    raise ValueError(f"Nummern fehlen in der Stadtdatei, zum Beispiel {fehlen.iloc[0]}.")
daten = daten.drop(columns="_merge")

kategorien = ["Hauptkategorie", "Unterkategorie"]
for spalte in kategorien:
    daten[spalte] = daten[spalte].str.strip().replace("", "Ohne Angabe").fillna("Ohne Angabe")

## 3. LDA und NMF getrennt auszählen.
# Jede Meldung erhält jeweils eine Zeile für LDA und eine für NMF.
lang = daten.melt(
    id_vars=kategorien, value_vars=modelle, var_name="Modell", value_name="Thema"
)


def kategorien_je_thema(spalten):
    schluessel = ["Modell", "Thema"]
    t = lang.groupby(schluessel + spalten, dropna=False).size().reset_index(name="Meldungen")

    # Der Prozentwert bezieht sich jeweils auf ein Thema eines Verfahrens.
    t["Thema gesamt"] = t.groupby(schluessel, dropna=False)["Meldungen"].transform("sum")
    t["Anteil im Thema"] = t["Meldungen"] / t["Thema gesamt"]
    return t.sort_values(["Modell", "Thema", "Meldungen"], ascending=[True, True, False])


haupt = kategorien_je_thema(["Hauptkategorie"])

# Manche Unterkategorien haben in mehreren Hauptkategorien denselben Namen.
# Deshalb wird die Kombination aus beiden Kategorien betrachtet.
unter = kategorien_je_thema(["Hauptkategorie", "Unterkategorie"])

## 4. NMF-Thema 2 mit allen analysierten Meldungen vergleichen.
gruppe = daten.loc[daten["NMF B"] == 2]
if gruppe.empty:
    raise ValueError("Die Zuordnungsdatei enthält keine Meldung für NMF B, Thema 2.")

fokus = pd.DataFrame({
    "Meldungen NMF 2": gruppe["Hauptkategorie"].value_counts(),
    "Meldungen gesamt": daten["Hauptkategorie"].value_counts(),
}).fillna(0).astype(int)

fokus["Anteil NMF 2"] = fokus["Meldungen NMF 2"] / len(gruppe)
fokus["Anteil gesamt"] = fokus["Meldungen gesamt"] / len(daten)
fokus = fokus.rename_axis("Hauptkategorie").reset_index().sort_values(
    "Meldungen NMF 2", ascending=False
)

## 5. Excel-Tabellen mit Filtern und lesbaren Prozentwerten speichern.
ziel = ordner / "08_kategorienvergleich.xlsx"

with pd.ExcelWriter(ziel, engine="openpyxl") as excel:
    for titel, tabelle, breiten in [
        ("NMF 2 im Vergleich", fokus, [38, 22, 22, 19, 19]),
        ("Hauptkategorien", haupt, [14, 11, 38, 17, 18, 19]),
        ("Unterkategorien", unter, [14, 11, 38, 46, 17, 18, 19]),
        ("Meldungen", daten, [16, 12, 12, 38, 46]),
    ]:
        tabelle.to_excel(excel, sheet_name=titel, index=False, freeze_panes=(1, 0))
        blatt = excel.sheets[titel]
        blatt.auto_filter.ref = blatt.dimensions

        for buchstabe, name, breite in zip("ABCDEFG", tabelle.columns, breiten):
            blatt.column_dimensions[buchstabe].width = breite
            if name.startswith("Anteil"):
                for zelle in blatt[buchstabe][1:]:
                    zelle.number_format = "0.00%"

print("Verknüpfte Meldungen:", len(daten))
print("Meldungen in NMF-Thema 2:", len(gruppe))
print(fokus.head(4).to_string(index=False, formatters={
    "Anteil NMF 2": "{:.2%}".format,
    "Anteil gesamt": "{:.2%}".format,
}))
print("Gespeichert unter", ziel)